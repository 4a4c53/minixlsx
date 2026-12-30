// Reglas de nombre de hoja de Excel, centralizadas para que creación, lectura y
// escritura las compartan. Workbook.renameSheet también las usa.

import { isMinixlsxError, rangeError, typeError } from './errors.ts'

import type { ErrorCode, MinixlsxError } from './errors.ts'

export const MAX_SHEET_NAME_LENGTH = 31
export const INVALID_SHEET_NAME_CHARS = /[\\/?*[\]:]/

/** Motivo concreto por el que un nombre de hoja es inválido. */
export type SheetNameRule = 'empty' | 'too-long' | 'invalid-chars' | 'duplicate'

/** Error de nombre de hoja: un error de minixlsx con código `SHEET_NAME` y la regla incumplida. */
export interface SheetNameError extends MinixlsxError {
	code: 'SHEET_NAME'
	rule: SheetNameRule
}

/**
 * Indica si `err` es un error de validación de nombre de hoja producido por minixlsx.
 * Equivale a `isMinixlsxError(err, 'SHEET_NAME')`, con el tipo que expone `rule`.
 */
export function isSheetNameError(err: unknown): err is SheetNameError {
	return isMinixlsxError(err, 'SHEET_NAME')
}

/** @internal Añade la regla a un error con código `SHEET_NAME`. */
export function sheetNameError<E extends Error>(rule: SheetNameRule, err: E): E & SheetNameError {
	return Object.assign(err, { rule }) as E & SheetNameError
}

function ruleError(rule: SheetNameRule, make: (code: ErrorCode, message: string) => Error, message: string): Error {
	return sheetNameError(rule, make('SHEET_NAME', message))
}

/**
 * Valida un nombre de hoja contra las reglas de Excel; lanza si es inválido.
 * `existingNames` son los nombres ya presentes en el libro (comparación sin distinguir mayúsculas).
 */
export function validateSheetName(name: string, existingNames: readonly string[]): void {
	if (typeof name !== 'string' || !name.length) {
		throw ruleError('empty', typeError, 'El nombre de la hoja debe ser una cadena no vacía')
	}
	if (name.length > MAX_SHEET_NAME_LENGTH) {
		throw ruleError('too-long', rangeError, `Excel limita los nombres de hoja a ${MAX_SHEET_NAME_LENGTH} caracteres`)
	}
	if (INVALID_SHEET_NAME_CHARS.test(name)) {
		throw ruleError('invalid-chars', rangeError, `Nombre de hoja inválido "${name}": no puede contener \\ / ? * [ ] :`)
	}
	if (existingNames.some((n) => n.toLowerCase() === name.toLowerCase())) {
		throw ruleError('duplicate', rangeError, `Ya existe una hoja llamada "${name}"`)
	}
}
