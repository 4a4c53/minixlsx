import { rangeError, typeError } from './errors.ts'
import { colToName, MAX_COLS, MAX_ROWS, parseRef } from './utils.ts'

/**
 * Límite predeterminado de celdas (filas × columnas) que `toRows()` y `toObjects()` aceptan
 * materializar. Ambos construyen la matriz densa del rango ocupado, así que un archivo con
 * una sola celda en una esquina lejana (p. ej. XFD1048576) forzaría miles de millones de
 * entradas y agotaría la memoria. Se puede ajustar por llamada con la opción `maxCells`.
 */
export const DEFAULT_MAX_CELLS = 20_000_000

export interface DenseOptions {
	/** Máximo de celdas (rowCount × colCount) a materializar; `Infinity` desactiva el límite. */
	maxCells?: number
}

/** Valor que puede contener una celda. */
export type CellValue = string | number | boolean | Date | null

/** Entrada aceptada al escribir una celda: un valor, o un objeto con fórmula. */
export type CellInput = CellValue | undefined | { value?: CellValue; formula?: string | null }

interface CellData {
	formula: string | null
	value: CellValue
}

/**
 * Normaliza la fórmula de una celda. OOXML almacena las fórmulas sin el `=` inicial que
 * el usuario teclea en Excel; escribirlo tal cual (`<f>=SUM(A1)</f>`) produce un archivo
 * que Excel pide reparar. Se acepta y elimina exactamente un `=` inicial, de modo que
 * `'=SUM(A1)'` y `'SUM(A1)'` son equivalentes. Una fórmula vacía o ausente equivale a ninguna.
 */
function normalizeFormula(formula: string | null | undefined): string | null {
	if (formula == null || formula === '') return null
	if (typeof formula !== 'string') throw typeError('CELL_INVALID', 'La fórmula debe ser una cadena')
	const body = formula.startsWith('=') ? formula.slice(1) : formula
	if (!body.length) throw typeError('CELL_INVALID', `Fórmula vacía: "${formula}"`)
	return body
}

/**
 * Una hoja de cálculo. Las celdas se indexan desde 1 (fila 1, columna 1 = "A1").
 * Valores soportados: string, number, boolean, Date, null y { value, formula }.
 */
export class Sheet {
	readonly name: string
	/**
	 * @internal Celdas pobladas agrupadas por fila: fila → (columna → celda). Las claves
	 * numéricas evitan crear y trocear una cadena "fila,col" en cada acceso, y escribir la
	 * hoja recorre las filas sin tener que ordenar todas las celdas a la vez.
	 */
	_rows = new Map<number, Map<number, CellData>>()
	/** @internal */ _maxRow = 0
	/** @internal */ _maxCol = 0
	/** @internal Última fila ocupada por addRow(), aunque estuviera vacía: reserva su sitio. */
	_reservedRow = 0
	/**
	 * @internal Al borrar la celda que definía el máximo las dimensiones quedan pendientes de
	 * recalcular. Recorrer todas las celdas en cada borrado haría cuadrático vaciar una hoja
	 * desde el final; en su lugar se recalcula una sola vez, cuando algo las consulta.
	 */
	_boundsDirty = false

	constructor(name: string) {
		this.name = name
	}

	/** Asigna un valor por referencia A1, p. ej. setCell('B2', 42). */
	setCell(ref: string, value: CellInput): this {
		const { row, col } = parseRef(ref)
		return this.setCellAt(row, col, value)
	}

	/** Asigna un valor por coordenadas (fila y columna desde 1). */
	setCellAt(row: number, col: number, value: CellInput): this {
		if (!Number.isInteger(row) || row < 1 || row > MAX_ROWS || !Number.isInteger(col) || col < 1 || col > MAX_COLS) {
			throw rangeError('INVALID_ARGUMENT', `Coordenadas de celda inválidas: fila ${row}, columna ${col}`)
		}
		let cell: CellData
		if (value !== null && typeof value === 'object' && !(value instanceof Date)) {
			cell = { formula: normalizeFormula(value.formula), value: value.value ?? null }
		} else {
			cell = { formula: null, value: value ?? null }
		}
		if (typeof cell.value === 'number' && !Number.isFinite(cell.value)) {
			throw typeError('CELL_INVALID', `Valor numérico no representable en Excel: ${cell.value}`)
		}
		if (cell.value instanceof Date && Number.isNaN(cell.value.getTime())) {
			throw typeError('CELL_INVALID', 'Fecha inválida (Invalid Date) no representable en Excel')
		}
		let cols = this._rows.get(row)
		if (cell.value == null && !cell.formula) {
			// Si la celda borrada era la que definía el máximo, las dimensiones se recalculan (en diferido).
			if (cols?.delete(col)) {
				if (!cols.size) this._rows.delete(row)
				if (row === this._maxRow || col === this._maxCol) this._boundsDirty = true
			}
			return this
		}
		if (!cols) {
			cols = new Map()
			this._rows.set(row, cols)
		}
		cols.set(col, cell)
		// Con las dimensiones pendientes, _maxRow/_maxCol son cotas superiores del rango real;
		// ampliarlas aquí sigue siendo correcto y el recálculo diferido dará el mismo resultado.
		if (row > this._maxRow) this._maxRow = row
		if (col > this._maxCol) this._maxCol = col
		return this
	}

	/** @internal Recalcula rowCount/colCount a partir de las celdas pobladas y las filas reservadas. */
	_bounds(): void {
		if (!this._boundsDirty) return
		this._boundsDirty = false
		let maxRow = this._reservedRow
		let maxCol = 0
		for (const [r, cols] of this._rows) {
			if (r > maxRow) maxRow = r
			for (const c of cols.keys()) if (c > maxCol) maxCol = c
		}
		this._maxRow = maxRow
		this._maxCol = maxCol
	}

	/** Añade una fila al final. Los huecos se indican con null/undefined. */
	addRow(values: CellInput[]): this {
		this._bounds()
		const row = this._maxRow + 1
		values.forEach((v, i) => {
			if (v != null) this.setCellAt(row, i + 1, v)
		})
		if (row > this._maxRow) this._maxRow = row // cuenta también filas vacías
		this._reservedRow = row
		return this
	}

	/** Añade varias filas. */
	addRows(rows: CellInput[][]): this {
		for (const r of rows) this.addRow(r)
		return this
	}

	/** Valor de una celda por referencia A1 (null si está vacía). */
	cell(ref: string): CellValue {
		const { row, col } = parseRef(ref)
		return this.cellAt(row, col)
	}

	/** Valor de una celda por coordenadas (null si está vacía). */
	cellAt(row: number, col: number): CellValue {
		return this._rows.get(row)?.get(col)?.value ?? null
	}

	/** Fórmula de una celda, si tiene. */
	formula(ref: string): string | null {
		const { row, col } = parseRef(ref)
		return this._rows.get(row)?.get(col)?.formula ?? null
	}

	get rowCount(): number {
		this._bounds()
		return this._maxRow
	}

	get colCount(): number {
		this._bounds()
		return this._maxCol
	}

	/** @internal Rechaza materializar un rango denso mayor que `maxCells`. */
	_checkDense(maxCells: number): void {
		if (!(maxCells > 0)) throw rangeError('INVALID_ARGUMENT', 'maxCells debe ser un número positivo')
		this._bounds()
		const cells = this._maxRow * this._maxCol
		if (cells > maxCells) {
			throw rangeError(
				'LIMIT_EXCEEDED',
				`La hoja "${this.name}" ocupa ${this._maxRow} filas × ${this._maxCol} columnas (${cells} celdas), ` +
					`por encima del límite de ${maxCells}. Use cellAt() o eleve la opción maxCells si el tamaño es legítimo.`,
			)
		}
	}

	/** Todos los datos como matriz de filas; celdas vacías como null. */
	toRows({ maxCells = DEFAULT_MAX_CELLS }: DenseOptions = {}): CellValue[][] {
		this._checkDense(maxCells)
		const out: CellValue[][] = []
		for (let r = 0; r < this._maxRow; r++) out.push(new Array<CellValue>(this._maxCol).fill(null))
		// Recorre solo las celdas pobladas en lugar de consultar el Map por cada posición del rectángulo.
		for (const [r, cols] of this._rows) {
			const line = out[r - 1]
			for (const [c, cell] of cols) line[c - 1] = cell.value
		}
		return out
	}

	/**
	 * Datos como array de objetos usando una fila como cabecera.
	 * Cabeceras vacías usan la letra de columna. Filas totalmente vacías se omiten.
	 * Una cabecera repetida recibe el sufijo `_2`, `_3`… hasta ser única, para que
	 * ninguna columna se pierda al pisar a otra con el mismo nombre.
	 */
	toObjects({
		headerRow = 1,
		maxCells = DEFAULT_MAX_CELLS,
	}: { headerRow?: number } & DenseOptions = {}): Record<string, CellValue>[] {
		this._checkDense(maxCells)
		const headers: string[] = []
		const used = new Set<string>()
		const headerCells = this._rows.get(headerRow)
		for (let c = 1; c <= this._maxCol; c++) {
			const v = headerCells?.get(c)?.value ?? null
			const base = v == null ? colToName(c) : String(v)
			let header = base
			for (let n = 2; used.has(header); n++) header = `${base}_${n}`
			used.add(header)
			headers.push(header)
		}
		const out: Record<string, CellValue>[] = []
		// Solo las filas con celdas pueden producir un objeto: las vacías se omiten sin recorrerlas.
		const dataRows = [...this._rows].filter(([r]) => r > headerRow).sort((a, b) => a[0] - b[0])
		for (const [, cols] of dataRows) {
			let hasData = false
			const entries = headers.map((h, i): [string, CellValue] => {
				const v = cols.get(i + 1)?.value ?? null
				if (v != null) hasData = true
				return [h, v]
			})
			// Object.fromEntries define propiedades propias: una cabecera "__proto__" tomada del
			// archivo queda como clave normal en lugar de reemplazar el prototipo del objeto.
			if (hasData) out.push(Object.fromEntries(entries))
		}
		return out
	}
}
