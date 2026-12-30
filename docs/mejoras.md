# Mejoras de ingeniería y tooling

Cambios que no añaden funcionalidad visible pero reducen riesgo, mejoran la
experiencia de desarrollo o la calidad del paquete publicado.

## Integración continua y calidad

- [x] **Añadir CI.** Resuelto en PR #2 (`.github/workflows/ci.yml`: lint, typecheck, cobertura con umbrales y tests en Node 22/24 con dos husos horarios). Nota original: no existía `.github/`. Un workflow que ejecute `pnpm install --frozen-lockfile`,
  `pnpm lint`, `pnpm typecheck`, `pnpm test` y `pnpm build` en Node 22 y 24 evitaría
  regresiones y validaría el `prepack` antes de publicar.
- [x] **Cobertura de tests.** Resuelto en PR #2 con `pnpm test:coverage` y umbrales fijados a la cobertura alcanzada.
- [x] **`CHANGELOG.md`** Resuelto con la versión 0.3.0. Nota original: siguiendo Keep a Changelog, alimentado por los commits
  convencionales que ya exige `.agents/skills/semantic-commits`.
- [x] **Prueba de compatibilidad con Excel/LibreOffice.** Resuelto con el job `LibreOffice` de la CI
  (`test/interop/libreoffice.ts`). Nota original: un test que abra el archivo con
  LibreOffice headless (`soffice --convert-to csv`) en CI detectaría archivos que Excel
  "repara", como el caso de la fórmula con `=`.
- [x] **Fuzzing ligero** de `read()`. Resuelto con `test/fuzz.test.ts` (ver
  [seguridad.md](seguridad.md#8-fuzzing-de-read)).

## Errores y mensajes

- [x] **Errores tipados con código.** Hecho en `claude/typed-errors` (ver README, "Error codes"). Los consumidores y los propios tests dependen de
  regex sobre el mensaje. Proponer `class MinixlsxError extends Error { code: 'ZIP_CORRUPT' | 'XML_MALFORMED' | 'SHEET_NAME' | 'LIMIT_EXCEEDED' | … }`
  y subclases donde aporte. Mantener los `TypeError`/`RangeError` actuales como base
  donde ya existan para no romper `instanceof`.
- [ ] **Idioma de los mensajes.** El README está en inglés y los errores en español. Para
  un paquete npm público conviene un único idioma en los mensajes (inglés), dejando los
  comentarios del código como están si el equipo lo prefiere.

## Rendimiento

- [x] **Perfil de lectura.** Tras el cambio al escáner lineal, leer 200 000 filas × 5
  columnas tarda ~2,9 s. El coste dominante ahora es `setCellAt` con claves de cadena
  `"fila,col"` y el `Map`. Valorar claves numéricas (`row * 16384 + col`) o un `Map` por fila.
- [x] **Escritura.** 200 000 filas tardan ~3–4 s. `sheetToXml` ordena todas las celdas con
  `sort`; mantener las filas en un `Map<number, Map<number, CellData>>` evitaría el
  `split(',')` y la ordenación global.
- [x] **`toObjects()`** es ahora algo más lento que `toRows()` por `Object.fromEntries`.
  Aceptable, pero si se optimiza `toRows` conviene construir `toObjects` sobre él.
  *Hecho los tres:* las celdas se guardan en un `Map` por fila, la escritura ordena por filas
  y `toObjects()` recorre solo las filas pobladas. Con 1 000 000 de filas, construir la hoja
  pasa de ~6 s a ~2,5 s, `toBuffer()` de ~15 s a ~9 s, `read()` de ~17 s a ~10 s y
  `toObjects()` de ~3,8 s a ~1,9 s. Además, el CRC usa `zlib.crc32` nativo y
  `toBuffer({ compressionLevel })` permite elegir el nivel de deflate.

## Paquete y build

- [ ] **`sideEffects: false`** en `package.json` para que los bundlers eliminen código no usado.
- [ ] **Salida determinista.** El ZIP usa `new Date()` como timestamp DOS, así que dos
  exportaciones idénticas difieren si cruzan un segundo. Añadir una opción
  `toBuffer({ date })` o una variable de entorno `SOURCE_DATE_EPOCH` para tests y
  builds reproducibles.
- [x] **Estructura de `dist/`.** Resuelto en el PR 10: `rootDir: "src"` deja la salida en
  `dist/index.js`, y el alias `imports` ya no existe. Nota original: con `rootDir: "."` la
  salida quedaba en `dist/src/…`.
- [ ] **Aviso de pnpm** sobre `packageManager` y `devEngines.packageManager` en cada
  comando. Ya está documentado como esperado; valorar quitar `packageManager` cuando
  Corepack deje de ser relevante para el equipo.
- [ ] **`engines.node`** dice `>=22` pero el desarrollo exige 22.18. Documentado en el
  README; añadir un `.nvmrc` o `.node-version` con `22.18` ayuda a los editores.

## Documentación

- [ ] Documentar el consumo de memoria esperado de `read()` y los límites configurables
  (`maxDecompressedSize`, `maxCells`) con ejemplos.
- [ ] Documentar las limitaciones de lectura conocidas (fórmulas compartidas, namespaces
  con prefijo, errores de celda) hasta que se resuelvan.
- [ ] Añadir una sección "Security" al README raíz que enlace a la política de reporte
  (`SECURITY.md`) y resuma las defensas.
