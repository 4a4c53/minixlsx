import assert from 'node:assert/strict'
import { describe, test } from 'node:test'

import { isSheetNameError, read, Workbook } from '../src/index.ts'

function bookWith(...names: string[]): Workbook {
	const wb = new Workbook()
	for (const name of names) wb.addSheet(name).setCell('A1', name)
	return wb
}

describe('removeSheet', () => {
	test('quita por nombre sin distinguir mayúsculas y devuelve la hoja', () => {
		const wb = bookWith('Ventas', 'Gastos', 'Resumen')
		const removed = wb.removeSheet('gastos')
		assert.equal(removed.name, 'Gastos')
		assert.equal(removed.cell('A1'), 'Gastos')
		assert.deepEqual(wb.sheetNames, ['Ventas', 'Resumen'])
		assert.equal(wb.sheet('Gastos'), null)
	})

	test('quita por índice desde 0', () => {
		const wb = bookWith('A', 'B', 'C')
		assert.equal(wb.removeSheet(0).name, 'A')
		assert.equal(wb.removeSheet(1).name, 'C')
		assert.deepEqual(wb.sheetNames, ['B'])
	})

	test('el libro escrito solo contiene las hojas restantes, en orden', () => {
		const wb = bookWith('A', 'B', 'C')
		wb.removeSheet('B')
		const back = read(wb.toBuffer())
		assert.deepEqual(back.sheetNames, ['A', 'C'])
		assert.equal(back.sheet('C')?.cell('A1'), 'C')
	})

	test('lanza un RangeError si la hoja no existe y no cambia el libro', () => {
		const wb = bookWith('A', 'B')
		for (const missing of ['Z', 2, -1, 0.5, Number.NaN]) {
			assert.throws(
				() => wb.removeSheet(missing),
				{ code: 'SHEET_NOT_FOUND', name: 'RangeError' },
				`no lanzó para ${String(missing)}`,
			)
		}
		assert.throws(() => wb.removeSheet('Z'), { code: 'SHEET_NOT_FOUND', message: /No existe ninguna hoja llamada "Z"/ })
		assert.throws(() => wb.removeSheet(5), { code: 'SHEET_NOT_FOUND', message: /No existe ninguna hoja con índice 5/ })
		assert.deepEqual(wb.sheetNames, ['A', 'B'])
	})

	test('se puede quitar la última hoja; escribir el libro vacío sigue fallando', () => {
		const wb = bookWith('A')
		wb.removeSheet('A')
		assert.deepEqual(wb.sheetNames, [])
		assert.throws(() => wb.toBuffer(), { code: 'WORKBOOK_EMPTY', message: /al menos una hoja/ })
	})

	test('addSheet() sin nombre no repite el de una hoja que sigue en el libro', () => {
		const wb = new Workbook()
		wb.addSheet()
		wb.addSheet()
		wb.removeSheet('Hoja1')
		assert.equal(wb.addSheet().name, 'Hoja3')
		assert.deepEqual(wb.sheetNames, ['Hoja2', 'Hoja3'])
	})

	test('addSheet() sin nombre salta un HojaN ocupado con otras mayúsculas', () => {
		const wb = new Workbook()
		wb.addSheet('HOJA2')
		assert.equal(wb.addSheet().name, 'Hoja3')
	})
})

describe('renameSheet', () => {
	test('cambia el nombre por nombre o índice y devuelve la misma hoja', () => {
		const wb = bookWith('Ventas', 'Gastos')
		const before = wb.sheet('Gastos')
		const renamed = wb.renameSheet('gastos', 'Costes')
		assert.equal(renamed, before)
		assert.equal(renamed.name, 'Costes')
		assert.equal(wb.renameSheet(0, 'Ingresos').name, 'Ingresos')
		assert.deepEqual(wb.sheetNames, ['Ingresos', 'Costes'])
		assert.equal(wb.sheet('Gastos'), null)
		assert.equal(wb.sheet('costes'), renamed)
	})

	test('el libro escrito usa el nombre nuevo', () => {
		const wb = bookWith('Hoja1')
		wb.renameSheet('Hoja1', 'Datos & más')
		const back = read(wb.toBuffer())
		assert.deepEqual(back.sheetNames, ['Datos & más'])
		assert.equal(back.sheet(0)?.cell('A1'), 'Hoja1')
	})

	test('permite cambiar solo mayúsculas del propio nombre, o dejarlo igual', () => {
		const wb = bookWith('datos', 'Otra')
		assert.equal(wb.renameSheet('datos', 'Datos').name, 'Datos')
		assert.equal(wb.renameSheet('Datos', 'Datos').name, 'Datos')
		assert.deepEqual(wb.sheetNames, ['Datos', 'Otra'])
	})

	test('valida el nombre nuevo con las reglas de addSheet y no cambia nada si falla', () => {
		const wb = bookWith('A', 'B')
		const cases: Array<[unknown, string, ErrorConstructor]> = [
			['', 'empty', TypeError],
			[42, 'empty', TypeError],
			['x'.repeat(32), 'too-long', RangeError],
			['a:b', 'invalid-chars', RangeError],
			['b', 'duplicate', RangeError],
		]
		for (const [name, rule, ErrorClass] of cases) {
			try {
				wb.renameSheet('A', name as string)
				assert.fail(`debería haber lanzado para ${String(name)}`)
			} catch (err) {
				assert.ok(err instanceof ErrorClass, `clase inesperada para ${String(name)}`)
				assert.ok(isSheetNameError(err))
				assert.equal(err.rule, rule)
			}
		}
		assert.deepEqual(wb.sheetNames, ['A', 'B'])
	})

	test('lanza un RangeError si la hoja no existe', () => {
		const wb = bookWith('A')
		assert.throws(() => wb.renameSheet('Z', 'Nueva'), {
			code: 'SHEET_NOT_FOUND',
			message: /No existe ninguna hoja llamada "Z"/,
		})
		assert.throws(() => wb.renameSheet(1, 'Nueva'), { code: 'SHEET_NOT_FOUND', name: 'RangeError' })
		assert.deepEqual(wb.sheetNames, ['A'])
	})

	test('una hoja leída de un archivo también se puede renombrar', () => {
		const back = read(bookWith('Origen').toBuffer())
		back.renameSheet('Origen', 'Destino')
		assert.deepEqual(read(back.toBuffer()).sheetNames, ['Destino'])
	})
})
