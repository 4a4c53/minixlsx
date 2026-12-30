// Fuzzing ligero de read(): genera variantes corruptas de libros válidos y comprueba que el
// lector o bien devuelve exactamente los mismos datos, o bien lanza un Error propio.
//
// Hay dos familias de mutaciones:
// - bytes: se altera el contenedor ZIP ya comprimido. El CRC protege el contenido de cada
//   parte, así que si read() tiene éxito, los datos deben ser idénticos a los del original;
//   cualquier diferencia son datos a medias (una parte perdida que se ignoró sin avisar).
// - xml: se altera el texto de una parte y se vuelve a empaquetar. Aquí el resultado puede
//   cambiar, pero read() solo puede terminar bien o lanzar un `MinixlsxError` descriptivo; un
//   TypeError o un RangeError de V8 delatan un fallo interno del lector.

import { readFileSync } from 'node:fs'

import { isMinixlsxError, MinixlsxError, read, Workbook } from '../../src/index.ts'
import { unzipSync, zipSync } from '../../src/zip.ts'

/** Generador pseudoaleatorio mulberry32: reproducible a partir de una semilla de 32 bits. */
export function mulberry32(seed: number): () => number {
	let s = seed >>> 0
	return () => {
		s = (s + 0x6d2b79f5) >>> 0
		let t = s
		t = Math.imul(t ^ (t >>> 15), t | 1)
		t ^= t + Math.imul(t ^ (t >>> 7), t | 61)
		return ((t ^ (t >>> 14)) >>> 0) / 4_294_967_296
	}
}

/** Semilla de un caso concreto: así cada caso se reproduce sin ejecutar los anteriores. */
export function caseSeed(seed: number, index: number): number {
	return (Math.imul(seed ^ 0x9e3779b9, 0x85ebca6b) + Math.imul(index + 1, 0xc2b2ae35)) >>> 0
}

// Fragmentos que suelen romper un escáner XML o las conversiones del lector.
const TOKENS = [
	'<',
	'>',
	'"',
	"'",
	'/>',
	'</row>',
	'</c>',
	'<row r="1">',
	'<c r="A1">',
	'<v>',
	'</v>',
	't="s"',
	't="d"',
	'r="0"',
	's="1"',
	'&#x110000;',
	'&#99999999999;',
	'&amp;',
	'_x0000_',
	'99999999999',
	'-1',
	'NaN',
	'1e999',
	'[',
	'XFD1048576',
	'\u0000',
]

/** Libros de partida: uno escrito por minixlsx y los dos de otros productores de test/fixtures. */
export function corpus(): Buffer[] {
	const wb = new Workbook()
	const datos = wb.addSheet('Datos')
	datos.addRow(['texto', 42, -3.5, true, new Date(2026, 6, 2, 14, 35, 20)])
	datos.addRow(['con "comillas" & <tags>', { formula: 'B1*2', value: 84 }, null, false, 'áéíóú 漢字'])
	datos.addRow([1e-9, 123_456_789.125, '_x0041_', '  espacios  ', new Date(1900, 0, 1)])
	wb.addSheet('Segunda').addRow(['otra hoja'])
	const fixture = (name: string): Buffer => readFileSync(new URL(`../fixtures/${name}`, import.meta.url))
	return [wb.toBuffer(), fixture('openpyxl.xlsx'), fixture('libreoffice.xlsx')]
}

/** Altera de 1 a 4 veces el contenedor: invierte bits, sobrescribe, borra o inserta bytes, o lo trunca. */
export function mutateBytes(buf: Buffer, rnd: () => number): Buffer {
	const int = (n: number): number => Math.floor(rnd() * n)
	let out = Buffer.from(buf)
	const ops = 1 + int(4)
	for (let k = 0; k < ops && out.length > 0; k++) {
		const p = int(out.length)
		switch (int(5)) {
			case 0:
				out[p] ^= 1 << int(8)
				break
			case 1:
				out[p] = int(256)
				break
			case 2:
				out = Buffer.concat([out.subarray(0, p), out.subarray(p + 1 + int(16))])
				break
			case 3:
				out = Buffer.concat([out.subarray(0, p), Buffer.from([int(256)]), out.subarray(p)])
				break
			default:
				out = out.subarray(0, p)
		}
	}
	return out
}

/** Altera de 1 a 3 veces el texto de una parte XML y vuelve a empaquetar el libro. */
export function mutateXml(buf: Buffer, rnd: () => number): Buffer {
	const int = (n: number): number => Math.floor(rnd() * n)
	const files = unzipSync(buf)
	const names = [...files.keys()].filter((n) => n.endsWith('.xml') || n.endsWith('.rels'))
	const name = names[int(names.length)]
	let xml = (files.get(name) ?? Buffer.alloc(0)).toString('utf8')
	const ops = 1 + int(3)
	for (let k = 0; k < ops; k++) {
		const p = int(xml.length + 1)
		switch (int(4)) {
			case 0:
				xml = xml.slice(0, p) + TOKENS[int(TOKENS.length)] + xml.slice(p)
				break
			case 1:
				xml = xml.slice(0, p) + xml.slice(p + 1 + int(20))
				break
			case 2: {
				// Duplica un fragmento del propio documento en otra posición.
				const from = int(xml.length + 1)
				xml = xml.slice(0, p) + xml.slice(from, from + 1 + int(200)) + xml.slice(p)
				break
			}
			default:
				xml = xml.slice(0, p) + String.fromCharCode(int(128)) + xml.slice(p + 1)
		}
	}
	files.set(name, Buffer.from(xml))
	return zipSync([...files].map(([n, data]) => ({ data, name: n })))
}

/** Límite de celdas al materializar: una mutación puede situar una celda en XFD1048576. */
const MAX_CELLS = 1_000_000

/** Los datos de un libro en una forma comparable: nombre y filas de cada hoja, con fechas en ISO. */
export function snapshot(wb: Workbook): string {
	return JSON.stringify(wb.sheets.map((s) => [s.name, s.toRows({ maxCells: MAX_CELLS })]))
}

export interface FuzzFailure {
	index: number
	mode: 'bytes' | 'xml'
	problem: string
}

function describeThrown(err: unknown): string {
	return err instanceof Error ? `${err.constructor.name}: ${err.message}` : `${typeof err}: ${String(err)}`
}

/**
 * Ejecuta el caso `index` de la semilla `seed` sobre `bases` (con sus `expected` ya calculados).
 * Devuelve la descripción del problema, o null si el lector se comportó bien.
 */
export function runCase(seed: number, index: number, bases: Buffer[], expected: string[]): FuzzFailure | null {
	const rnd = mulberry32(caseSeed(seed, index))
	const base = Math.floor(rnd() * bases.length)
	const mode = rnd() < 0.5 ? 'bytes' : 'xml'
	const input = mode === 'bytes' ? mutateBytes(bases[base], rnd) : mutateXml(bases[base], rnd)

	let wb: Workbook
	try {
		wb = read(input)
	} catch (err) {
		// Solo se aceptan los errores propios del lector: un MinixlsxError (no un TypeError o
		// RangeError, aunque lleven código) con un mensaje descriptivo.
		if (err instanceof MinixlsxError && err.constructor === MinixlsxError && err.message) return null
		return { index, mode, problem: `read() lanzó ${describeThrown(err)}` }
	}

	let got: string
	try {
		got = snapshot(wb)
		for (const s of wb.sheets) s.toObjects({ maxCells: MAX_CELLS })
	} catch (err) {
		// El único error esperable aquí es el límite de maxCells.
		if (isMinixlsxError(err, 'LIMIT_EXCEEDED') && err.message.includes('maxCells')) return null
		return { index, mode, problem: `leer los datos lanzó ${describeThrown(err)}` }
	}
	if (mode === 'bytes' && got !== expected[base]) {
		return { index, mode, problem: `read() devolvió datos distintos del original sin lanzar error: ${got}` }
	}
	return null
}
