import { describe, expect, it } from 'vitest'
import { createToolCallLimiter } from '../src/index'

function deferred<T = void>() {
  let resolve!: (value: T) => void
  let reject!: (reason?: unknown) => void
  const promise = new Promise<T>((res, rej) => {
    resolve = res
    reject = rej
  })
  return { promise, resolve, reject }
}

describe('tool call concurrency limiter', () => {
  it('caps total in-flight calls at 4 while a poll request is active', async () => {
    const limiter = createToolCallLimiter({ maxConcurrent: 4, reservedPollSlots: 1 })
    let inFlight = 0
    let peakInFlight = 0

    const pollGate = deferred()
    const pollPromise = limiter.run('office_editor_poll', async () => {
      inFlight += 1
      peakInFlight = Math.max(peakInFlight, inFlight)
      try {
        await pollGate.promise
        return 'poll-done'
      } finally {
        inFlight -= 1
      }
    })

    const gates = Array.from({ length: 8 }, () => deferred())
    const fontPromises = gates.map((gate, index) =>
      limiter.run('office_editor_read_font_chunk', async () => {
        inFlight += 1
        peakInFlight = Math.max(peakInFlight, inFlight)
        try {
          await gate.promise
          return index
        } finally {
          inFlight -= 1
        }
      }),
    )

    await Promise.resolve()
    expect(inFlight).toBe(4)

    for (const gate of gates) {
      gate.resolve()
      await Promise.resolve()
    }
    expect(await Promise.all(fontPromises)).toEqual([0, 1, 2, 3, 4, 5, 6, 7])
    expect(peakInFlight).toBe(4)

    pollGate.resolve()
    expect(await pollPromise).toBe('poll-done')
  })

  it('keeps one reserved slot for office_editor_poll when non-poll slots are saturated', async () => {
    const limiter = createToolCallLimiter({ maxConcurrent: 4, reservedPollSlots: 1 })
    const nonPollGates = [deferred(), deferred(), deferred(), deferred()]
    const started: string[] = []

    const nonPollTasks = nonPollGates.map((gate, index) =>
      limiter.run('office_editor_read_font_chunk', async () => {
        started.push(`font-${index}`)
        await gate.promise
      }),
    )

    await Promise.resolve()
    expect(started).toEqual(['font-0', 'font-1', 'font-2'])

    let pollStarted = false
    const pollTask = limiter.run('office_editor_poll', async () => {
      pollStarted = true
    })

    await pollTask
    expect(pollStarted).toBe(true)

    for (const gate of nonPollGates) gate.resolve()
    await Promise.all(nonPollTasks)
  })

  it('releases slots when a call rejects so queued calls continue', async () => {
    const limiter = createToolCallLimiter({ maxConcurrent: 2, reservedPollSlots: 1 })
    await expect(
      limiter.run('office_editor_read_font_chunk', async () => {
        throw new Error('boom')
      }),
    ).rejects.toThrow('boom')

    await expect(
      limiter.run('office_editor_read_font_chunk', async () => 'ok'),
    ).resolves.toBe('ok')
  })
})
