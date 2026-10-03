import { useCallback, useEffect, useRef, useState } from 'react'
import { GraphError, isGraphError } from '../services/graphClient'

const STALE_AFTER_MS = 60_000
/** A load that hasn't settled by now shows an error with Retry instead of skeletons forever. */
const GIVE_UP_AFTER_MS = 30_000

function withTimeout<T>(p: Promise<T>): Promise<T> {
  return new Promise<T>((resolve, reject) => {
    const timer = setTimeout(
      () => reject(new GraphError('network', 'Excel is taking too long to respond. Check your connection and try again.')),
      GIVE_UP_AFTER_MS,
    )
    p.then(resolve, reject).finally(() => clearTimeout(timer))
  })
}

/**
 * Loads a day's snapshot from Excel, reloading when the day changes or when the app
 * returns to the foreground after a while (picks up edits made directly in Excel).
 * `load` must be a stable function.
 */
export function useDayData<T extends { day: string }>(load: () => Promise<T>, day: string, onAuthLost: () => void) {
  const [data, setData] = useState<T | null>(null)
  const [error, setError] = useState<unknown>(null)
  const loadedAt = useRef(0)

  const fetchNow = useCallback(
    (isCancelled: () => boolean = () => false) =>
      withTimeout(load()).then(
        (next) => {
          if (isCancelled()) return
          loadedAt.current = Date.now()
          setData(next)
          setError(null)
        },
        (e: unknown) => {
          if (isCancelled()) return
          setError(e)
          if (isGraphError(e, 'auth')) onAuthLost()
        },
      ),
    [load, onAuthLost],
  )

  useEffect(() => {
    let cancelled = false
    void fetchNow(() => cancelled)
    return () => {
      cancelled = true
    }
  }, [day, fetchNow])

  useEffect(() => {
    const onVisible = () => {
      if (document.visibilityState === 'visible' && Date.now() - loadedAt.current > STALE_AFTER_MS) void fetchNow()
    }
    document.addEventListener('visibilitychange', onVisible)
    return () => document.removeEventListener('visibilitychange', onVisible)
  }, [fetchNow])

  const retry = () => {
    setError(null)
    void fetchNow()
  }

  // A snapshot from before midnight is never shown as "today".
  const current = data && data.day === day ? data : null
  return { data: current, setData, error, loading: !current && error === null, retry }
}
