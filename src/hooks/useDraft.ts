import { useEffect, useState } from 'react'

/**
 * useState backed by sessionStorage. Keeps half-typed entries alive across a
 * reconnect redirect or an accidental refresh. Not a data store — Excel is.
 */
export function useDraft<T>(key: string, initial: T) {
  const storageKey = `daybook:draft:${key}`
  const [value, setValue] = useState<T>(() => {
    try {
      const saved = sessionStorage.getItem(storageKey)
      return saved ? (JSON.parse(saved) as T) : initial
    } catch {
      return initial
    }
  })
  useEffect(() => {
    try {
      sessionStorage.setItem(storageKey, JSON.stringify(value))
    } catch {
      /* storage unavailable (private mode) — the draft just won't survive a reload */
    }
  }, [storageKey, value])
  return [value, setValue] as const
}
