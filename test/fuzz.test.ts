import assert from 'node:assert/strict'
import { test } from 'node:test'
import { Worker } from 'node:worker_threads'

import type { FuzzFailure } from './helpers/fuzz.ts'

// Fuzzing ligero de read() (ver test/helpers/fuzz.ts). La semilla es fija para que la CI sea
// reproducible; para buscar más a fondo:
//   FUZZ_RUNS=200000 FUZZ_SEED=7 node --test test/fuzz.test.ts
const runs = Number(process.env.FUZZ_RUNS ?? 2000)
const seed = Number(process.env.FUZZ_SEED ?? 0x5eed)
/** Sin avance durante este tiempo, el caso en curso se considera colgado. */
const HANG_MS = 10_000

test(`read() sobre ${runs} libros corruptos (semilla ${seed}) lanza Error o devuelve los datos completos`, async () => {
	const progress = new Int32Array(new SharedArrayBuffer(4))
	const worker = new Worker(new URL('./helpers/fuzz-worker.ts', import.meta.url), {
		workerData: { progress, runs, seed },
	})
	const failures = await new Promise<FuzzFailure[]>((resolve, reject) => {
		let last = -1
		let lastChange = Date.now()
		const watchdog = setInterval(() => {
			const current = Atomics.load(progress, 0)
			if (current !== last) {
				last = current
				lastChange = Date.now()
			} else if (Date.now() - lastChange > HANG_MS) {
				clearInterval(watchdog)
				void worker.terminate()
				reject(new Error(`read() se colgó en el caso ${current} (FUZZ_SEED=${seed})`))
			}
		}, 250)
		worker.once('message', (result: FuzzFailure[]) => {
			clearInterval(watchdog)
			resolve(result)
		})
		worker.once('error', (err) => {
			clearInterval(watchdog)
			reject(err)
		})
	})
	await worker.terminate()
	const report = failures.map((f) => `caso ${f.index} (${f.mode}): ${f.problem.slice(0, 300)}`).join('\n')
	assert.equal(failures.length, 0, `FUZZ_SEED=${seed}\n${report}`)
})
