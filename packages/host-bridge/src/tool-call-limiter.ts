export interface ToolCallLimiterOptions {
  maxConcurrent?: number
  reservedPollSlots?: number
}

export interface ToolCallLimiter {
  run<T>(toolName: string, task: () => Promise<T>): Promise<T>
}

interface QueuedTask {
  execute: () => void
}

/**
 * Bounds in-flight MCP `callServerTool` requests to stay within host limits
 * (Antigravity enforces 4 concurrent calls per view) while reserving capacity
 * for the wakeable `office_editor_poll` loop.
 */
export function createToolCallLimiter(options: ToolCallLimiterOptions = {}): ToolCallLimiter {
  const maxConcurrent = Math.max(1, options.maxConcurrent ?? 4)
  const reservedPollSlots = Math.min(maxConcurrent - 1, Math.max(0, options.reservedPollSlots ?? 1))
  const nonPollLimit = Math.max(1, maxConcurrent - reservedPollSlots)

  let activeTotal = 0
  let activeNonPoll = 0
  const pollQueue: QueuedTask[] = []
  const nonPollQueue: QueuedTask[] = []

  const drain = (): void => {
    while (activeTotal < maxConcurrent && pollQueue.length > 0) {
      const next = pollQueue.shift()!
      next.execute()
    }
    while (activeTotal < maxConcurrent && activeNonPoll < nonPollLimit && nonPollQueue.length > 0) {
      const next = nonPollQueue.shift()!
      next.execute()
    }
  }

  return {
    run<T>(toolName: string, task: () => Promise<T>): Promise<T> {
      const isPoll = toolName === 'office_editor_poll'
      return new Promise<T>((resolve, reject) => {
        const start = () => {
          activeTotal += 1
          if (!isPoll) activeNonPoll += 1
          Promise.resolve()
            .then(task)
            .then(resolve, reject)
            .finally(() => {
              activeTotal -= 1
              if (!isPoll) activeNonPoll -= 1
              drain()
            })
        }

        if (isPoll) {
          if (activeTotal < maxConcurrent) {
            start()
          } else {
            pollQueue.push({ execute: start })
          }
          return
        }

        if (activeTotal < maxConcurrent && activeNonPoll < nonPollLimit) {
          start()
        } else {
          nonPollQueue.push({ execute: start })
        }
      })
    },
  }
}
