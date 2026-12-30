import assert from 'node:assert/strict'
import { deflateRawSync } from 'node:zlib'
import { describe, test } from 'node:test'

import { isMinixlsxError, isSheetNameError, MinixlsxError, read, Workbook } from '../src/index.ts'
import { unzipSync, zipSync } from '../src/zip.ts'
import { buildXlsx, workbook, worksheet } from './helpers/xlsx.ts'

/** Devuelve lo que lanza `fn`, para inspeccionarlo. */
function thrown(fn: () => unknown): unknown {
	try {
		fn()
	} catch (err) {
		return err
	}
	return assert.fail('debería haber lanzado')
}

describe('MinixlsxError', () => {
	test('los errores de lectura son MinixlsxError con código y nombre propios', () => {
		const err = thrown(() => read(Buffer.from('no es un xlsx')))
		assert.ok(err instanceof MinixlsxError)
		assert.ok(err instanceof Error)
		assert.equal(err.code, 'ZIP_CORRUPT')
		assert.equal(err.name, 'MinixlsxError')
		assert.match(String(err), /^MinixlsxError: /)
	})

	test('los TypeError y RangeError de siempre lo siguen siendo y además son MinixlsxError', () => {
		const range = thrown(() => new Workbook().addSheet('a/b'))
		assert.ok(range instanceof RangeError)
		assert.ok(range instanceof MinixlsxError)
		assert.equal(range.name, 'RangeError')
		assert.equal(range.code, 'SHEET_NAME')

		const type = thrown(() => new Workbook().addSheet('X').setCell('A1', Number.NaN))
		assert.ok(type instanceof TypeError)
		assert.ok(type instanceof MinixlsxError)
		assert.equal(type.code, 'CELL_INVALID')
	})

	test('un Error ajeno con una propiedad code no pasa por error de minixlsx', () => {
		const impostor = Object.assign(new Error('otra cosa'), { code: 'ZIP_CORRUPT' })
		assert.equal(impostor instanceof MinixlsxError, false)
		assert.equal(isMinixlsxError(impostor), false)
		assert.equal(isMinixlsxError({ code: 'ZIP_CORRUPT', message: 'x' }), false)
		assert.equal(isMinixlsxError(null), false)
	})

	test('isMinixlsxError filtra por código', () => {
		const err = thrown(() => new Workbook().toBuffer())
		assert.ok(isMinixlsxError(err))
		assert.ok(isMinixlsxError(err, 'WORKBOOK_EMPTY'))
		assert.equal(isMinixlsxError(err, 'ZIP_CORRUPT'), false)
	})

	test('se puede crear y heredar; una subclase usa el instanceof normal', () => {
		class MyError extends MinixlsxError {}
		const own = new MyError('INVALID_ARGUMENT', 'mío')
		assert.ok(own instanceof MyError)
		assert.ok(own instanceof MinixlsxError)
		assert.ok(isMinixlsxError(own, 'INVALID_ARGUMENT'))
		const other = thrown(() => new Workbook().addSheet(''))
		assert.equal(other instanceof MyError, false)
	})

	test('el código se serializa y la marca no', () => {
		const err = thrown(() => new Workbook().removeSheet('Z'))
		assert.deepEqual(Object.keys(err as object), ['code'])
		assert.equal(JSON.stringify(err), '{"code":"SHEET_NOT_FOUND"}')
	})
})

describe('códigos', () => {
	const xlsx = (rows: string) => buildXlsx({ sheetXml: worksheet(rows), workbookXml: workbook() })

	const cases: Array<[string, () => unknown]> = [
		['ZIP_CORRUPT', () => unzipSync(Buffer.from('nada'))],
		['XML_MALFORMED', () => read(xlsx('<row r="1"><c r="A1"><v>1</v></c>'))],
		['CELL_INVALID', () => read(xlsx('<row r="x"><c r="A1"><v>1</v></c></row>'))],
		['SHEET_NOT_FOUND', () => new Workbook().renameSheet(0, 'Nueva')],
		['WORKBOOK_EMPTY', () => new Workbook().toBuffer()],
		['NOT_IMPLEMENTED', () => read(Buffer.alloc(0), { invalidSheetNames: 'preserve' })],
		['INVALID_ARGUMENT', () => zipSync([], { level: -1 })],
		['LIMIT_EXCEEDED', () => new Workbook().addSheet('X').setCell('XFD1048576', 1).toRows()],
	]
	for (const [code, fn] of cases) {
		test(code, () => {
			assert.throws(fn, { code })
		})
	}

	test('ZIP_UNSUPPORTED y WORKBOOK_INVALID', () => {
		const zipped = zipSync([{ data: Buffer.from('hola'), name: 'a.txt' }], { level: 0 })
		zipped.writeUInt16LE(99, zipped.indexOf(Buffer.from([0x50, 0x4b, 0x01, 0x02])) + 10)
		assert.throws(() => unzipSync(zipped), { code: 'ZIP_UNSUPPORTED' })
		assert.throws(() => read(zipSync([{ data: Buffer.from('x'), name: 'a.txt' }])), { code: 'WORKBOOK_INVALID' })
	})
})

describe('causa del error', () => {
	test('un fallo de inflado conserva el error de zlib como cause', () => {
		const data = Buffer.from('a'.repeat(1000))
		const zipped = zipSync([{ data, name: 'a.txt' }])
		const deflated = deflateRawSync(data)
		const start = zipped.indexOf(deflated)
		zipped.fill(0xff, start, start + 4)
		const err = thrown(() => unzipSync(zipped))
		assert.ok(isMinixlsxError(err, 'ZIP_CORRUPT'))
		assert.ok(err.cause instanceof Error)
	})

	test('superar el presupuesto al inflar es LIMIT_EXCEEDED, no ZIP_CORRUPT', () => {
		const zipped = zipSync([{ data: Buffer.alloc(100_000), name: 'a.txt' }])
		assert.throws(() => unzipSync(zipped, { maxTotalSize: 1000 }), { code: 'LIMIT_EXCEEDED' })
	})

	test('un nombre de hoja inválido al leer es un error de nombre de hoja con índice y cause', () => {
		const err = thrown(() => read(buildXlsx({ sheetXml: worksheet(''), workbookXml: workbook('a:b') })))
		assert.ok(isSheetNameError(err))
		assert.equal(err.rule, 'invalid-chars')
		assert.match(err.message, /índice 0 \("a:b"\) \[regla: invalid-chars\]/)
		assert.ok(isSheetNameError(err.cause))
	})
})
