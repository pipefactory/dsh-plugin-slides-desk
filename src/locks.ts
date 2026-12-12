/** Serialize work per key; one rejected task never blocks the next. */
export class KeyedLock {
  private readonly chains = new Map<string, Promise<void>>()

  async run<T>(key: string, task: () => Promise<T>): Promise<T> {
    const previous = this.chains.get(key) ?? Promise.resolve()
    let release!: () => void
    const gate = new Promise<void>((resolve) => {
      release = resolve
    })
    const chained = previous.then(() => gate)
    this.chains.set(key, chained)
    await previous
    try {
      return await task()
    } finally {
      release()
      if (this.chains.get(key) === chained) this.chains.delete(key)
    }
  }
}
