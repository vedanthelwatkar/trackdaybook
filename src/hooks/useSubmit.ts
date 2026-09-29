import { useCallback, useEffect, useRef, useState } from 'react'
import { describeError, isGraphError } from '../services/graphClient'

export type SubmitState = 'idle' | 'saving' | 'saved'

/**
 * Wraps a save so it can't run twice at once, turns failures into a sentence that says
 * plainly that nothing was saved, and exposes a brief "saved" state for feedback.
 */
export function useSubmit(noun: string, onAuthLost: () => void) {
  const [state, setState] = useState<SubmitState>('idle')
  const [error, setError] = useState<string | null>(null)
  const busy = useRef(false)
  const savedTimer = useRef<number | undefined>(undefined)

  useEffect(() => () => window.clearTimeout(savedTimer.current), [])

  const run = useCallback(
    async (save: () => Promise<void>): Promise<boolean> => {
      if (busy.current) return false
      busy.current = true
      setState('saving')
      setError(null)
      try {
        await save()
        setState('saved')
        window.clearTimeout(savedTimer.current)
        savedTimer.current = window.setTimeout(() => setState('idle'), 1600)
        return true
      } catch (e) {
        setState('idle')
        if (isGraphError(e, 'auth')) {
          setError('Microsoft access expired. Sign in again to continue. Your entry is still here.')
          onAuthLost()
        } else if (isGraphError(e, 'data')) {
          setError(`${describeError(e)} Your entry is still here.`)
        } else {
          setError(`Couldn't save that ${noun}. ${describeError(e)} Your entry is still here, so try again.`)
        }
        return false
      } finally {
        busy.current = false
      }
    },
    [noun, onAuthLost],
  )

  const clearError = useCallback(() => setError(null), [])
  return { state, error, run, clearError }
}
