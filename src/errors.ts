// Errores propios de minixlsx: todos llevan un `code` estable para distinguirlos sin
// depender del texto del mensaje, que puede cambiar (por ejemplo, al traducirlo).

/**
 * Motivo de un error de minixlsx:
 *
 * - `ZIP_CORRUPT`: el contenedor ZIP está dañado o truncado.
 * - `ZIP_UNSUPPORTED`: el ZIP usa algo que minixlsx no soporta (ZIP64, otro método de compresión).
 * - `XML_MALFORMED`: una parte XML está mal formada.
 * - `WORKBOOK_INVALID`: falta una parte o una relación que el libro necesita, o no tiene hojas.
 * - `CELL_INVALID`: una fila o celda del archivo es inválida, o un valor no se puede escribir en Excel.
 * - `SHEET_NAME`: un nombre de hoja incumple las reglas de Excel (ver `isSheetNameError`).
 * - `SHEET_NOT_FOUND`: no hay ninguna hoja con ese nombre o índice.
 * - `LIMIT_EXCEEDED`: se supera un límite de tamaño de minixlsx o del formato.
 * - `INVALID_ARGUMENT`: un argumento u opción tiene un valor inválido.
 * - `WORKBOOK_EMPTY`: se intenta escribir un libro sin hojas.
 * - `NOT_IMPLEMENTED`: la opción existe pero todavía no está implementada.
 */
export type ErrorCode =
	| 'ZIP_CORRUPT'
	| 'ZIP_UNSUPPORTED'
	| 'XML_MALFORMED'
	| 'WORKBOOK_INVALID'
	| 'CELL_INVALID'
	| 'SHEET_NAME'
	| 'SHEET_NOT_FOUND'
	| 'LIMIT_EXCEEDED'
	| 'INVALID_ARGUMENT'
	| 'WORKBOOK_EMPTY'
	| 'NOT_IMPLEMENTED'

// Marca no enumerable que solo llevan los errores creados aquí, para que un Error ajeno
// con una propiedad `code` no pase por error de minixlsx.
const BRAND: unique symbol = Symbol('minixlsx.error')

function brand<E extends Error>(err: E, code: ErrorCode): E & { code: ErrorCode } {
	Object.defineProperty(err, BRAND, { value: true })
	return Object.assign(err, { code })
}

/**
 * Error lanzado por minixlsx. Los errores que ya eran `TypeError` o `RangeError` lo siguen
 * siendo, para no romper `instanceof`, y además cumplen `err instanceof MinixlsxError`.
 */
export class MinixlsxError extends Error {
	readonly code: ErrorCode

	constructor(code: ErrorCode, message: string, options?: ErrorOptions) {
		super(message, options)
		this.code = code
		Object.defineProperty(this, BRAND, { value: true })
	}
}

// En el prototipo y no en cada instancia, para que `name` no aparezca al serializar el error.
Object.defineProperty(MinixlsxError.prototype, 'name', { configurable: true, value: 'MinixlsxError', writable: true })

// `err instanceof MinixlsxError` reconoce también los TypeError y RangeError de minixlsx, que
// no pueden heredar de esta clase. Una subclase conserva el comportamiento normal de instanceof.
Object.defineProperty(MinixlsxError, Symbol.hasInstance, {
	value: function (this: unknown, value: unknown): boolean {
		if (this !== MinixlsxError) return Function.prototype[Symbol.hasInstance].call(this, value)
		return isMinixlsxError(value)
	},
})

/**
 * Indica si `err` es un error lanzado por minixlsx y, si se pasa `code`, si tiene ese código.
 * Equivale a `err instanceof MinixlsxError`, con el filtro de código opcional.
 */
export function isMinixlsxError(err: unknown, code?: ErrorCode): err is MinixlsxError {
	return (
		err instanceof Error &&
		(err as { [BRAND]?: true })[BRAND] === true &&
		(code === undefined || (err as MinixlsxError).code === code)
	)
}

/** @internal `RangeError` de minixlsx con código. */
export function rangeError(code: ErrorCode, message: string): RangeError & { code: ErrorCode } {
	return brand(new RangeError(message), code)
}

/** @internal `TypeError` de minixlsx con código. */
export function typeError(code: ErrorCode, message: string): TypeError & { code: ErrorCode } {
	return brand(new TypeError(message), code)
}
