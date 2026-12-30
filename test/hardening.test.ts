import assert from 'node:assert/strict'
import { describe, test } from 'node:test'

import { read, Workbook } from '../src/index.ts'
import { colToName, MAX_COLS, MAX_ROWS, nameToCol, parseRef } from '../src/utils.ts'
import { unzipSync, zipSync } from '../src/zip.ts'
import { buildXlsx, buildXlsxWithSheetNames, NS, NSR, XML_DECL } from './helpers/xlsx.ts'

describe('escritura robusta', () => {
	test('límites de fila y columna de Excel se validan', () => {
		assert.throws(() => colToName(MAX_COLS + 1), { code: 'INVALID_ARGUMENT', name: 'RangeError' })
		assert.throws(() => nameToCol('XFE'), { code: 'INVALID_ARGUMENT', name: 'RangeError' })
		assert.throws(() => parseRef(`A${MAX_ROWS + 1}`), { code: 'INVALID_ARGUMENT', name: 'RangeError' })

		const s = new Workbook().addSheet('X')
		assert.throws(() => s.setCellAt(MAX_ROWS + 1, 1, 'x'), { code: 'INVALID_ARGUMENT', name: 'RangeError' })
		assert.throws(() => s.setCellAt(1, MAX_COLS + 1, 'x'), { code: 'INVALID_ARGUMENT', name: 'RangeError' })
		s.setCellAt(MAX_ROWS, MAX_COLS, 'esquina') // el límite exacto es válido
		assert.equal(s.cellAt(MAX_ROWS, MAX_COLS), 'esquina')
	})

	test('una Date inválida (Invalid Date) se rechaza en vez de corromper el archivo', () => {
		const s = new Workbook().addSheet('X')
		assert.throws(() => s.setCell('A1', new Date(Number.NaN)), { code: 'CELL_INVALID', name: 'TypeError' })
		assert.throws(() => s.setCell('A1', { value: new Date(Number.NaN) }), { code: 'CELL_INVALID', name: 'TypeError' })
	})

	test('una hoja dispersa con celdas en esquinas lejanas se serializa en tiempo razonable', () => {
		const wb = new Workbook()
		const s = wb.addSheet('S')
		s.setCellAt(1, 1, 'a')
		s.setCellAt(MAX_ROWS, MAX_COLS, 'z')

		const start = performance.now()
		const buf = wb.toBuffer()
		const elapsed = performance.now() - start
		assert.ok(elapsed < 2000, `la serialización dispersa tardó ${elapsed}ms; ¿volvió el bucle denso maxRow×maxCol?`)

		const s2 = read(buf).sheet('S')
		assert.ok(s2)
		assert.equal(s2.cellAt(1, 1), 'a')
		assert.equal(s2.cellAt(MAX_ROWS, MAX_COLS), 'z')
	})

	test('la dimensión reportada refleja el rango realmente ocupado, no siempre A1', () => {
		const wb = new Workbook()
		const s = wb.addSheet('S')
		s.setCellAt(3, 2, 'x')
		s.setCellAt(5, 4, 'y')
		const files = unzipSync(wb.toBuffer())
		const xml = files.get('xl/worksheets/sheet1.xml')?.toString('utf8') ?? ''
		assert.match(xml, /<dimension ref="B3:D5"\/>/)
	})

	test('el count de sharedStrings cuenta referencias totales, no solo valores únicos', () => {
		const wb = new Workbook()
		wb.addSheet('S').addRow(['repe', 'repe', 'repe'])
		const files = unzipSync(wb.toBuffer())
		const xml = files.get('xl/sharedStrings.xml')?.toString('utf8') ?? ''
		assert.match(xml, /count="3" uniqueCount="1"/)
	})
})

describe('compatibilidad de lectura', () => {
	test('lee correctamente libros con sistema de fechas 1904 (Excel para Mac)', () => {
		const workbookXml =
			`${XML_DECL}<workbook xmlns="${NS}" xmlns:r="${NSR}"><workbookPr date1904="1"/>` +
			'<sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>'
		const stylesXml = `${XML_DECL}<styleSheet xmlns="${NS}"><cellXfs count="2"><xf numFmtId="0"/><xf numFmtId="14"/></cellXfs></styleSheet>`
		// serial 1 en el sistema 1904 (época 1904-01-01) es 1904-01-02
		const sheetXml = `${XML_DECL}<worksheet xmlns="${NS}"><sheetData><row r="1"><c r="A1" s="1"><v>1</v></c></row></sheetData></worksheet>`

		const wb = read(buildXlsx({ workbookXml, sheetXml, stylesXml }))
		const cell = wb.sheet('S')?.cell('A1')
		assert.ok(cell instanceof Date)
		assert.equal(cell.getFullYear(), 1904)
		assert.equal(cell.getMonth(), 0)
		assert.equal(cell.getDate(), 2)
	})

	test('al escribir convierte fechas 1904 al sistema estándar 1900', () => {
		const workbookXml =
			`${XML_DECL}<workbook xmlns="${NS}" xmlns:r="${NSR}"><workbookPr date1904="1"/>` +
			'<sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>'
		const stylesXml = `${XML_DECL}<styleSheet xmlns="${NS}"><cellXfs count="2"><xf numFmtId="0"/><xf numFmtId="14"/></cellXfs></styleSheet>`
		const sheetXml = `${XML_DECL}<worksheet xmlns="${NS}"><sheetData><row r="1"><c r="A1" s="1"><v>1</v></c></row></sheetData></worksheet>`

		const wb = read(buildXlsx({ workbookXml, sheetXml, stylesXml }))
		const output = unzipSync(wb.toBuffer())
		const outputWorkbookXml = output.get('xl/workbook.xml')?.toString('utf8') ?? ''
		const outputSheetXml = output.get('xl/worksheets/sheet1.xml')?.toString('utf8') ?? ''

		assert.doesNotMatch(outputWorkbookXml, /date1904/) // la escritura siempre usa 1900
		// 1904-01-02 es el serial 1463 en el sistema estándar 1900.
		assert.match(outputSheetXml, /<c r="A1" s="1"><v>1463<\/v><\/c>/)

		const reread = read(wb.toBuffer())
		const cell = reread.sheet('S')?.cell('A1')
		assert.ok(cell instanceof Date)
		assert.equal(cell.getFullYear(), 1904)
		assert.equal(cell.getMonth(), 0)
		assert.equal(cell.getDate(), 2)
	})

	test('ignora las guías fonéticas <rPh> al leer shared strings', () => {
		const workbookXml =
			`${XML_DECL}<workbook xmlns="${NS}" xmlns:r="${NSR}">` +
			'<sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>'
		const sharedStringsXml =
			`${XML_DECL}<sst xmlns="${NS}" count="1" uniqueCount="1">` +
			'<si><t>漢字</t><rPh sb="0" eb="2"><t>かんじ</t></rPh><phoneticPr fontId="1"/></si></sst>'
		const sheetXml = `${XML_DECL}<worksheet xmlns="${NS}"><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c></row></sheetData></worksheet>`

		const wb = read(buildXlsx({ workbookXml, sheetXml, sharedStringsXml }))
		assert.equal(wb.sheet('S')?.cell('A1'), '漢字')
	})
})

describe('validación de nombres al leer', () => {
	test('lectura: nombre de hoja vacío se rechaza con índice y regla', () => {
		const buf = buildXlsxWithSheetNames([''])
		assert.throws(() => read(buf), { code: 'SHEET_NAME', message: /índice 0 \(""\) \[regla: empty\]/ })
	})

	test('lectura: nombre de hoja con caracteres inválidos se rechaza con índice y regla', () => {
		const buf = buildXlsxWithSheetNames(['a/b'])
		assert.throws(() => read(buf), { code: 'SHEET_NAME', message: /índice 0 \("a\/b"\) \[regla: invalid-chars\]/ })
	})

	test('lectura: nombre de hoja demasiado largo (>31 caracteres) se rechaza con índice y regla', () => {
		const longName = 'x'.repeat(32)
		const buf = buildXlsxWithSheetNames([longName])
		assert.throws(() => read(buf), {
			code: 'SHEET_NAME',
			message: new RegExp(`índice 0 \\("${longName}"\\) \\[regla: too-long\\]`),
		})
	})

	test('lectura: nombres de hoja duplicados sin distinguir mayúsculas se rechazan con índice y regla', () => {
		const buf = buildXlsxWithSheetNames(['Hoja', 'hoja'])
		assert.throws(() => read(buf), { code: 'SHEET_NAME', message: /índice 1 \("hoja"\) \[regla: duplicate\]/ })
	})

	test('lectura: la primera hoja inválida detiene la lectura sin sanear ni renombrar', () => {
		const buf = buildXlsxWithSheetNames(['Buena', 'Buena']) // duplicado exacto en el índice 1
		assert.throws(() => read(buf), { code: 'SHEET_NAME', message: /índice 1 \("Buena"\) \[regla: duplicate\]/ })
	})

	test('invalidSheetNames: "preserve" está reservado para el futuro y aún no está implementado', () => {
		const buf = buildXlsxWithSheetNames(['a/b'])
		assert.throws(() => read(buf, { invalidSheetNames: 'preserve' }), {
			code: 'NOT_IMPLEMENTED',
			message: /"preserve".*no está implementado/,
		})
		// El valor por defecto sigue siendo "error" y no cambia con esta opción presente pero sin usar.
		assert.throws(() => read(buf, {}), { code: 'SHEET_NAME', message: /\[regla: invalid-chars\]/ })
	})
})

describe('contenido corrupto al leer', () => {
	test('lectura: error descriptivo ante una referencia de celda malformada', () => {
		const workbookXml =
			`${XML_DECL}<workbook xmlns="${NS}" xmlns:r="${NSR}">` +
			'<sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>'
		const sheetXml = `${XML_DECL}<worksheet xmlns="${NS}"><sheetData><row r="1"><c r="1A"><v>1</v></c></row></sheetData></worksheet>`

		assert.throws(() => read(buildXlsx({ workbookXml, sheetXml })), {
			code: 'CELL_INVALID',
			message: /Referencia de celda inválida/,
		})
	})

	test('lectura: contenido numérico corrupto en una celda con estilo de fecha se rechaza', () => {
		const workbookXml =
			`${XML_DECL}<workbook xmlns="${NS}" xmlns:r="${NSR}">` +
			'<sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>'
		const stylesXml = `${XML_DECL}<styleSheet xmlns="${NS}"><cellXfs count="2"><xf numFmtId="0"/><xf numFmtId="14"/></cellXfs></styleSheet>`
		const sheetXml = `${XML_DECL}<worksheet xmlns="${NS}"><sheetData><row r="1"><c r="A1" s="1"><v>no-es-un-numero</v></c></row></sheetData></worksheet>`

		assert.throws(() => read(buildXlsx({ workbookXml, sheetXml, stylesXml })), {
			code: 'CELL_INVALID',
			message: /Valor numérico inválido en A1 \(hoja "S"\)/,
		})
	})

	const workbookS =
		`${XML_DECL}<workbook xmlns="${NS}" xmlns:r="${NSR}">` +
		'<sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>'
	const withCell = (cell: string): string =>
		`${XML_DECL}<worksheet xmlns="${NS}"><sheetData><row r="1">${cell}</row></sheetData></worksheet>`
	const dateStyles = `${XML_DECL}<styleSheet xmlns="${NS}"><cellXfs count="2"><xf numFmtId="0"/><xf numFmtId="14"/></cellXfs></styleSheet>`

	test('lectura: un número no finito se rechaza indicando la celda', () => {
		const sheetXml = withCell('<c r="B1"><v>1e999</v></c>')
		assert.throws(() => read(buildXlsx({ sheetXml, workbookXml: workbookS })), {
			code: 'CELL_INVALID',
			message: /Valor numérico inválido en B1 \(hoja "S"\): "1e999"/,
		})
	})

	test('lectura: una fecha ilegible o fuera de rango se rechaza indicando la celda', () => {
		const iso = withCell('<c r="A1" t="d"><v>no-es-una-fecha</v></c>')
		assert.throws(() => read(buildXlsx({ sheetXml: iso, workbookXml: workbookS })), {
			code: 'CELL_INVALID',
			message: /Fecha inválida en A1 \(hoja "S"\)/,
		})
		const serial = withCell('<c r="C1" s="1"><v>1e300</v></c>')
		assert.throws(() => read(buildXlsx({ sheetXml: serial, stylesXml: dateStyles, workbookXml: workbookS })), {
			code: 'CELL_INVALID',
			message: /Fecha inválida en C1 \(hoja "S"\): "1e300"/,
		})
	})

	test('lectura: una columna más allá de XFD se rechaza indicando la hoja', () => {
		for (const ref of ['XFE1', 'ABCD1']) {
			const sheetXml = withCell(`<c r="${ref}"><v>1</v></c>`)
			assert.throws(() => read(buildXlsx({ sheetXml, workbookXml: workbookS })), {
				code: 'CELL_INVALID',
				message: new RegExp(`Referencia de celda inválida en la hoja "S": "${ref}"`),
			})
		}
	})
})

describe('columnas implícitas al leer', () => {
	test('lectura: celdas sin `r` más allá de XFD se rechazan indicando la fila y la hoja', () => {
		const workbookXml =
			`${XML_DECL}<workbook xmlns="${NS}" xmlns:r="${NSR}">` +
			'<sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>'
		const sheetXml = `${XML_DECL}<worksheet xmlns="${NS}"><sheetData><row r="1">${'<c><v>1</v></c>'.repeat(MAX_COLS + 1)}</row></sheetData></worksheet>`
		assert.throws(() => read(buildXlsx({ sheetXml, workbookXml })), {
			code: 'CELL_INVALID',
			message: new RegExp(`La fila 1 de la hoja "S" tiene más de ${MAX_COLS} columnas`),
		})
	})
})

describe('partes que faltan al leer', () => {
	// Antes, una hoja sin su parte se leía vacía y sin estilos las fechas se leían como números,
	// sin ningún error: datos a medias que el llamador no podía detectar.
	const without = (buf: Buffer, name: string): Buffer =>
		zipSync([...unzipSync(buf)].filter(([n]) => n !== name).map(([n, data]) => ({ data, name: n })))
	const libro = (): Buffer => {
		const wb = new Workbook()
		wb.addSheet('S').addRow(['texto', new Date(2026, 0, 2)])
		return wb.toBuffer()
	}

	test('una hoja cuya parte falta rompe la lectura', () => {
		assert.throws(() => read(without(libro(), 'xl/worksheets/sheet1.xml')), {
			code: 'WORKBOOK_INVALID',
			message: /Falta la parte "xl\/worksheets\/sheet1.xml" de la hoja "S"/,
		})
	})

	test('una parte de estilos o de cadenas declarada que falta rompe la lectura', () => {
		for (const part of ['xl/styles.xml', 'xl/sharedStrings.xml']) {
			assert.throws(() => read(without(libro(), part)), {
				code: 'WORKBOOK_INVALID',
				message: new RegExp(`Falta la parte "${part}" que declara el libro`),
			})
		}
	})
})
