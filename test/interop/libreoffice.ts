// Comprueba que LibreOffice abre lo que escribe minixlsx y muestra los mismos valores.
//
// Escribe varios libros, los convierte a CSV con LibreOffice sin interfaz (una hoja por
// archivo) y compara cada celda con lo esperado. Un archivo que LibreOffice no puede abrir
// no produce CSV, y uno que interpreta mal produce valores distintos: ambos casos fallan.
//
// No forma parte de `pnpm test` porque necesita LibreOffice instalado. En local:
//   pnpm test:libreoffice            (usa `soffice` del PATH, o la ruta de $SOFFICE)

import { execFileSync } from 'node:child_process'
import { mkdtempSync, readdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { pathToFileURL } from 'node:url'

import { Workbook } from '../../src/index.ts'

import type { WriteOptions } from '../../src/index.ts'

type Rows = string[][]

interface Case {
	file: string
	workbook: Workbook
	options?: WriteOptions
	/** Filas esperadas por hoja, tal como las muestra LibreOffice en el CSV. */
	expected: Record<string, Rows>
}

function tipos(): Case {
	const wb = new Workbook()
	wb.addSheet('Datos').addRows([
		['texto', 42, -3.5, true, false],
		[
			new Date(2026, 6, 2),
			new Date(2026, 6, 2, 14, 35, 20),
			{ formula: 'B1*2', value: 84 },
			// Sin valor cacheado: LibreOffice la recalcula al abrir.
			{ formula: 'B1+1' },
			'con "comillas" & <tags>',
		],
		['áéíóú 漢字', 'línea1\nlínea2', '_x0041_', '\u0001control', 1e-9],
		[new Date(1900, 2, 1), 123_456_789.125, -0, '', 'fin'],
	])
	wb.addSheet('Año & más').addRow(['otra hoja'])
	return {
		expected: {
			'Año & más': [['otra hoja']],
			Datos: [
				['texto', '42', '-3.5', 'TRUE', 'FALSE'],
				['07/02/2026', '07/02/2026 14:35:20', '84', '43', 'con "comillas" & <tags>'],
				['áéíóú 漢字', 'línea1\nlínea2', '_x0041_', '\u0001control', '0.000000001'],
				['03/01/1900', '123456789.125', '0', '', 'fin'],
			],
		},
		file: 'tipos.xlsx',
		workbook: wb,
	}
}

function disperso(): Case {
	const wb = new Workbook()
	const s = wb.addSheet('Disperso')
	s.setCell('A1', 'esquina')
	s.setCell('E10', 'lejos')
	s.setCell('C5', 5)
	const expected: Rows = Array.from({ length: 10 }, () => [])
	expected[0] = ['esquina']
	expected[4] = ['', '', '5']
	expected[9] = ['', '', '', '', 'lejos']
	return { expected: { Disperso: expected }, file: 'disperso.xlsx', workbook: wb }
}

function grande(level: number): Case {
	const wb = new Workbook()
	const s = wb.addSheet('Filas')
	const expected: Rows = []
	for (let r = 1; r <= 5000; r++) {
		s.addRow([r, `fila ${r}`, r * 0.25, r % 2 === 0])
		expected.push([String(r), `fila ${r}`, String(r * 0.25), r % 2 === 0 ? 'TRUE' : 'FALSE'])
	}
	return {
		expected: { Filas: expected },
		file: `grande-nivel-${level}.xlsx`,
		options: { compressionLevel: level },
		workbook: wb,
	}
}

/** CSV según RFC 4180: comas, comillas dobles y saltos de línea dentro de campos entrecomillados. */
function parseCsv(text: string): Rows {
	const rows: Rows = []
	let row: string[] = []
	let field = ''
	let quoted = false
	for (let i = 0; i < text.length; i++) {
		const ch = text[i]
		if (quoted) {
			if (ch !== '"') field += ch
			else if (text[i + 1] === '"') {
				field += '"'
				i++
			} else quoted = false
		} else if (ch === '"') quoted = true
		else if (ch === ',') {
			row.push(field)
			field = ''
		} else if (ch === '\n' || ch === '\r') {
			if (ch === '\r' && text[i + 1] === '\n') i++
			row.push(field)
			rows.push(row)
			row = []
			field = ''
		} else field += ch
	}
	if (field !== '' || row.length) rows.push([...row, field])
	return rows
}

/** Quita las celdas vacías al final de cada fila y las filas vacías al final de la hoja. */
function trim(rows: Rows): Rows {
	const out = rows.map((r) => {
		const copy = [...r]
		while (copy.length && copy[copy.length - 1] === '') copy.pop()
		return copy
	})
	while (out.length && out[out.length - 1].length === 0) out.pop()
	return out
}

const soffice = process.env.SOFFICE ?? 'soffice'
const dir = mkdtempSync(join(tmpdir(), 'minixlsx-lo-'))
const cases = [tipos(), disperso(), grande(6), grande(0)]
const problems: string[] = []

try {
	for (const c of cases) writeFileSync(join(dir, c.file), c.workbook.toBuffer(c.options))
	// Campos: separador `,`, comillas `"`, UTF-8, desde la fila 1, valores sin formato propio de
	// la celda salvo fechas, y el último `-1` exporta todas las hojas (`<libro>-<hoja>.csv`).
	const filter = 'csv:Text - txt - csv (StarCalc):44,34,76,1,,0,false,true,false,false,false,-1'
	execFileSync(
		soffice,
		[
			// Perfil propio: no choca con un LibreOffice abierto ni depende de la configuración local.
			`-env:UserInstallation=${pathToFileURL(join(dir, 'perfil')).href}`,
			'--headless',
			'--convert-to',
			filter,
			'--outdir',
			join(dir, 'csv'),
			...cases.map((c) => join(dir, c.file)),
		],
		// La configuración regional fija el formato de las fechas (MM/DD/YYYY con C.UTF-8).
		{ env: { ...process.env, LANG: 'C.UTF-8', LC_ALL: 'C.UTF-8' }, stdio: 'inherit' },
	)
	const produced = new Set(readdirSync(join(dir, 'csv')))

	for (const c of cases) {
		for (const [sheet, expected] of Object.entries(c.expected)) {
			const csv = `${c.file.replace(/\.xlsx$/, '')}-${sheet}.csv`
			if (!produced.has(csv)) {
				problems.push(`${c.file}: LibreOffice no produjo la hoja "${sheet}" (¿no pudo abrir el archivo?)`)
				continue
			}
			const actual = trim(parseCsv(readFileSync(join(dir, 'csv', csv), 'utf8')))
			const want = trim(expected)
			if (actual.length !== want.length) {
				problems.push(`${c.file} / ${sheet}: ${actual.length} filas, se esperaban ${want.length}`)
			}
			for (let r = 0; r < Math.min(actual.length, want.length); r++) {
				if (JSON.stringify(actual[r]) !== JSON.stringify(want[r])) {
					problems.push(
						`${c.file} / ${sheet}, fila ${r + 1}: ${JSON.stringify(actual[r])}, se esperaba ${JSON.stringify(want[r])}`,
					)
				}
			}
		}
	}
} finally {
	rmSync(dir, { force: true, recursive: true })
}

if (problems.length) {
	console.error(`LibreOffice no muestra lo que escribió minixlsx:\n- ${problems.slice(0, 20).join('\n- ')}`)
	process.exit(1)
}
console.log(`LibreOffice abrió ${cases.length} libros y muestra los valores esperados.`)
