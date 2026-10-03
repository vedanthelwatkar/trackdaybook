const trim = (s: string) => s.replace(/\.0$/, '')

/** Axis-sized rupees: ₹950, ₹1.2k, ₹3.4L. */
export function compactINR(n: number): string {
  const a = Math.abs(n)
  if (a >= 1e5) return `₹${trim((n / 1e5).toFixed(1))}L`
  if (a >= 1e3) return `₹${trim((n / 1e3).toFixed(1))}k`
  return `₹${Math.round(n)}`
}

/** Axis-sized minutes: 45m, 2h, 1.5h. */
export function compactMinutes(m: number): string {
  if (m < 60) return `${Math.round(m)}m`
  return `${trim((m / 60).toFixed(1))}h`
}
