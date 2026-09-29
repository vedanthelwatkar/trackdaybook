const inr = new Intl.NumberFormat('en-IN', { maximumFractionDigits: 2 })

export function formatINR(amount: number): string {
  return `₹${inr.format(amount)}`
}

export const MAX_AMOUNT = 10_000_000

/** Parses user input like "1,240.50". Returns null unless it is a positive amount with ≤ 2 decimals. */
export function parseAmount(input: string): number | null {
  const s = input.replace(/[,\s₹]/g, '')
  if (!/^\d+(\.\d{1,2})?$/.test(s)) return null
  const n = Number(s)
  return n > 0 && n <= MAX_AMOUNT ? n : null
}

/** Keeps only digits and one decimal point, and groups the integer part the Indian way while typing. */
export function formatAmountInput(input: string): string {
  const cleaned = input.replace(/[^\d.]/g, '')
  const [intPart = '', ...rest] = cleaned.split('.')
  const int = intPart.replace(/^0+(?=\d)/, '').slice(0, 8)
  const grouped = int ? inr.format(Number(int)) : ''
  if (rest.length === 0) return grouped
  return `${grouped || '0'}.${rest.join('').slice(0, 2)}`
}

/** Rounds away floating-point noise from repeated additions (0.1 + 0.2). */
export const roundMoney = (n: number) => Math.round(n * 100) / 100
