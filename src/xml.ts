// Helpers XML mínimos para el subconjunto SpreadsheetML que usa .xlsx.
//
// Todo el recorrido de elementos se hace con búsquedas lineales (indexOf) en lugar
// de expresiones regulares no ancladas: un archivo malicioso con miles de etiquetas
// sin cerrar hacía que patrones como `<row ...>([\s\S]*?)</row>` reexploraran el
// resto del documento por cada intento (coste cuadrático, ReDoS).

import { MinixlsxError } from './errors.ts'

const ESC: Record<string, string> = {
	"'": '&apos;',
	'"': '&quot;',
	'&': '&amp;',
	'<': '&lt;',
	'>': '&gt;',
}

const NAMED: Record<string, string> = {
	amp: '&',
	apos: "'",
	gt: '>',
	lt: '<',
	quot: '"',
}

export function esc(s: string): string {
	return s.replace(/[&<>"']/g, (ch) => ESC[ch])
}

/**
 * Decodifica entidades XML en una sola pasada, de modo que el resultado de una
 * entidad nunca se reinterpreta (`&#38;lt;` es el texto literal `&lt;`, no `<`).
 * Una referencia numérica fuera del rango Unicode lanza un error descriptivo.
 */
export function unesc(s: string): string {
	if (!s.includes('&')) return s
	return s.replace(/&(#x[0-9a-fA-F]+|#\d+|lt|gt|quot|apos|amp);/g, (m, body: string) => {
		if (body[0] !== '#') return NAMED[body]
		const cp = body[1] === 'x' ? Number.parseInt(body.slice(2), 16) : Number.parseInt(body.slice(1), 10)
		if (!Number.isSafeInteger(cp) || cp > 0x10ffff) {
			throw new MinixlsxError('XML_MALFORMED', `Entidad XML inválida: ${m}`)
		}
		return String.fromCodePoint(cp)
	})
}

// OOXML representa caracteres de control como _xHHHH_ dentro del texto.
export function encodeText(s: string): string {
	return esc(
		s.replace(/_x(?=[0-9A-Fa-f]{4}_)/g, '_x005F_x').replace(
			// biome-ignore lint/suspicious/noControlCharactersInRegex: OOXML exige codificar los caracteres de control como _xHHHH_
			/[\x00-\x08\x0B\x0C\x0E-\x1F\x7F]/g,
			(ch) => `_x${ch.charCodeAt(0).toString(16).toUpperCase().padStart(4, '0')}_`,
		),
	)
}

export function decodeText(s: string): string {
	return unesc(s).replace(/_x([0-9A-Fa-f]{4})_/g, (_, h: string) => String.fromCharCode(Number.parseInt(h, 16)))
}

function isSpace(code: number): boolean {
	return code === 0x20 || code === 0x09 || code === 0x0a || code === 0x0d
}

/**
 * Extrae el valor de un atributo de una cadena de atributos de etiqueta.
 *
 * Recorre los pares `nombre="valor"` en orden, en una sola pasada, y salta cada valor
 * entrecomillado entero: así un valor como `x=' r="C1"'` no puede hacerse pasar por el
 * atributo `r`. Ante una sintaxis inválida (sin `=`, sin comillas o con una comilla sin
 * cerrar) deja de buscar y devuelve null.
 */
export function attr(attrs: string, name: string): string | null {
	const n = attrs.length
	let i = 0
	while (i < n) {
		while (i < n && isSpace(attrs.charCodeAt(i))) i++
		if (i >= n) return null
		const nameStart = i
		while (i < n && attrs.charCodeAt(i) !== 0x3d /* = */ && !isSpace(attrs.charCodeAt(i))) i++
		const nameEnd = i
		while (i < n && isSpace(attrs.charCodeAt(i))) i++
		if (nameEnd === nameStart || attrs.charCodeAt(i) !== 0x3d) return null
		i++
		while (i < n && isSpace(attrs.charCodeAt(i))) i++
		const quote = attrs.charCodeAt(i)
		if (quote !== 0x22 && quote !== 0x27) return null
		const end = attrs.indexOf(attrs[i], i + 1)
		if (end < 0) return null
		if (nameEnd - nameStart === name.length && attrs.startsWith(name, nameStart)) return attrs.slice(i + 1, end)
		i = end + 1
	}
	return null
}

/**
 * Índice del `>` que cierra la etiqueta que empieza antes de `from`, o -1 si no lo hay.
 * Salta los valores entrecomillados: XML permite `>` (y `/>`) dentro de un valor de
 * atributo, y tomar ese `>` como cierre partía la etiqueta y podía perder celdas sin error.
 */
function tagEnd(xml: string, from: number): number {
	let quote = 0
	for (let i = from; i < xml.length; i++) {
		const code = xml.charCodeAt(i)
		if (quote !== 0) {
			if (code === quote) quote = 0
		} else if (code === 0x3e /* > */) {
			return i
		} else if (code === 0x22 || code === 0x27) {
			quote = code
		}
	}
	return -1
}

export interface XmlElement {
	/** Cadena de atributos tal cual aparece en la etiqueta de apertura. */
	attrs: string
	/** Contenido entre la apertura y el cierre; cadena vacía si es `<tag/>`. */
	inner: string
	/** Índice del `<` de apertura dentro del documento. */
	start: number
	/** Índice justo después del cierre (`</tag>` o `/>`). */
	end: number
}

/**
 * Recorre en tiempo lineal los elementos `<tag ...>…</tag>` y `<tag .../>` de `xml`.
 * No admite anidamiento de la misma etiqueta (ningún elemento que usa minixlsx lo hace).
 * Una etiqueta sin cerrar lanza un error descriptivo en lugar de degradar el rendimiento.
 */
export function* elements(xml: string, tag: string): Generator<XmlElement> {
	const open = `<${tag}`
	const close = `</${tag}>`
	let pos = 0
	while (true) {
		const start = xml.indexOf(open, pos)
		if (start < 0) return
		const afterName = start + open.length
		const next = xml.charCodeAt(afterName)
		// Debe seguir un espacio, `/` o `>`; si no, es otra etiqueta con este prefijo (<sheet vs <sheets).
		if (!(isSpace(next) || next === 0x2f || next === 0x3e)) {
			pos = afterName
			continue
		}
		const gt = tagEnd(xml, afterName)
		if (gt < 0) throw new MinixlsxError('XML_MALFORMED', `XML malformado: etiqueta <${tag}> sin cerrar`)
		if (xml.charCodeAt(gt - 1) === 0x2f) {
			yield { attrs: xml.slice(afterName, gt - 1), end: gt + 1, inner: '', start }
			pos = gt + 1
			continue
		}
		const end = xml.indexOf(close, gt + 1)
		if (end < 0) throw new MinixlsxError('XML_MALFORMED', `XML malformado: falta ${close}`)
		yield { attrs: xml.slice(afterName, gt), end: end + close.length, inner: xml.slice(gt + 1, end), start }
		pos = end + close.length
	}
}

/** Primer elemento `<tag>` de `xml`, o null si no existe. */
export function firstElement(xml: string, tag: string): XmlElement | null {
	for (const el of elements(xml, tag)) return el
	return null
}

/** Devuelve `xml` sin ningún elemento `<tag>` (con su contenido). */
export function stripElements(xml: string, tag: string): string {
	let out = ''
	let pos = 0
	for (const el of elements(xml, tag)) {
		out += xml.slice(pos, el.start)
		pos = el.end
	}
	return pos === 0 ? xml : out + xml.slice(pos)
}
