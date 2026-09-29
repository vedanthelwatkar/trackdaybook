export const MAX_SESSION_MINUTES = 24 * 60

/**
 * Accepts "1h 30m", "1h30m", "90m", "90", "1.5h", "2 hrs", "45 min", "1:30".
 * Returns whole minutes, or null if the input isn't a sensible duration.
 */
export function parseDuration(input: string): number | null {
  const s = input.trim().toLowerCase()
  if (!s) return null

  let minutes: number | null = null
  const clock = /^(\d{1,2}):([0-5]\d)$/.exec(s)
  const tokens = /^(?:(\d+(?:\.\d+)?)\s*h(?:ours?|rs?)?)?\s*(?:(\d+)\s*m(?:ins?|inutes?)?)?$/.exec(s)

  if (clock) minutes = Number(clock[1]) * 60 + Number(clock[2])
  else if (/^\d+$/.test(s)) minutes = Number(s)
  else if (tokens && (tokens[1] || tokens[2])) {
    minutes = Math.round(Number(tokens[1] ?? 0) * 60) + Number(tokens[2] ?? 0)
  }

  if (minutes === null || minutes <= 0 || minutes > MAX_SESSION_MINUTES) return null
  return minutes
}

/** 195 → "3h 15m", 40 → "40m", 120 → "2h". */
export function formatDuration(totalMinutes: number): string {
  const m = Math.max(0, Math.round(totalMinutes))
  const h = Math.floor(m / 60)
  const rest = m % 60
  if (h === 0) return `${rest}m`
  return rest === 0 ? `${h}h` : `${h}h ${rest}m`
}
