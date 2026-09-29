import { useEffect, useState } from 'react'
import { dayKey } from '../lib/dates'

/**
 * The current local day ("dd/mm/yyyy"). Re-checks every 30s and whenever the app
 * comes back to the foreground, so views roll over at midnight / month end on their own.
 */
export function useToday(): string {
  const [day, setDay] = useState(() => dayKey(new Date()))
  useEffect(() => {
    const check = () => setDay(dayKey(new Date()))
    const timer = window.setInterval(check, 30_000)
    document.addEventListener('visibilitychange', check)
    return () => {
      window.clearInterval(timer)
      document.removeEventListener('visibilitychange', check)
    }
  }, [])
  return day
}
