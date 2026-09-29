import { useState } from 'react'
import { describeError, isGraphError } from '../services/graphClient'

/** Deletes one of today's entries from Excel and reports a failure in words. */
export function useDelete<T>(noun: string, remove: (id: string) => Promise<T>, onDeleted: (next: T) => void, onAuthLost: () => void) {
  const [error, setError] = useState<string | null>(null)

  async function run(id: string): Promise<boolean> {
    setError(null)
    try {
      onDeleted(await remove(id))
      return true
    } catch (e) {
      console.warn(`[delete] ${noun} failed`, e)
      if (isGraphError(e, 'auth')) onAuthLost()
      setError(`Couldn't delete that ${noun}. ${describeError(e)}`)
      return false
    }
  }

  return { error, run }
}
