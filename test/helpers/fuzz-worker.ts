// Ejecuta los casos de fuzzing en un hilo aparte, para que el test pueda detectar un cuelgue
// (un bucle infinito en código síncrono no se puede interrumpir desde el mismo hilo).
// Antes de cada caso escribe su índice en `progress`; el test lo vigila y, si deja de
// avanzar, termina el hilo e informa del caso que se quedó colgado.

import { parentPort, workerData } from 'node:worker_threads'

import { read } from '../../src/index.ts'
import { corpus, runCase, snapshot } from './fuzz.ts'

import type { FuzzFailure } from './fuzz.ts'

const { progress, runs, seed } = workerData as { progress: Int32Array; runs: number; seed: number }

const bases = corpus()
const expected = bases.map((b) => snapshot(read(b)))
const failures: FuzzFailure[] = []
for (let i = 0; i < runs; i++) {
	Atomics.store(progress, 0, i)
	const failure = runCase(seed, i, bases, expected)
	if (failure) failures.push(failure)
}
parentPort?.postMessage(failures)
