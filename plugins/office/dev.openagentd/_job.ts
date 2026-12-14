// The plugin runtime interrupts JavaScript that runs for 5 s without yielding. A long job is written as a
// generator that yields between slices of work: `finish` runs it straight through (callers that cannot wait),
// `finishLater` hands control back to the runtime between slices, which restarts its clock.
export type Job<T> = Generator<void, T, void>

export function finish<T>(job: Job<T>): T {
  for (let step = job.next(); ; step = job.next()) if (step.done) return step.value
}

export async function finishLater<T>(job: Job<T>, pause: () => Promise<void>): Promise<T> {
  for (let step = job.next(); ; step = job.next()) {
    if (step.done) return step.value
    await pause()
  }
}

// Work between two yields: cells, or bytes of a part to compress or expand. About 0.1 s each in the runtime.
export const SLICE = 10_000
export const SLICE_BYTES = 256 * 1024

// A pause that only hands control back when `ms` have passed since it was made, and since it last did. A job
// yields every ~0.1 s of work, and a real pause is a host call, so a short job never pauses and a 3 s job
// pauses twice, not 30 times.
export function everyMs(pause: () => Promise<void>, ms: number, now: () => number = Date.now): () => Promise<void> {
  let last = now()
  return () => {
    if (now() - last < ms) return Promise.resolve()
    last = now()
    return pause()
  }
}
