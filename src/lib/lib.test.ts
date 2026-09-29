import { describe, expect, it } from 'vitest'
import { dayKey, normaliseDateCell, sheetName, timeOfDay } from './dates'
import { formatDuration, parseDuration } from './duration'
import { formatAmountInput, formatINR, parseAmount } from './money'

describe('parseAmount', () => {
  it.each([
    ['450', 450],
    ['1,240', 1240],
    ['₹ 99.5', 99.5],
    ['0.01', 0.01],
  ])('accepts %s', (input, expected) => expect(parseAmount(input)).toBe(expected))

  it.each(['', '0', '0.00', '-5', 'abc', '1.234', '12a', '1e3', '.', '100000001'])('rejects %j', (input) =>
    expect(parseAmount(input)).toBeNull(),
  )
})

describe('formatAmountInput', () => {
  it('groups Indian style and limits decimals', () => {
    expect(formatAmountInput('123456')).toBe('1,23,456')
    expect(formatAmountInput('1240.567')).toBe('1,240.56')
    expect(formatAmountInput('-45abc')).toBe('45')
    expect(formatAmountInput('.5')).toBe('0.5')
    expect(formatAmountInput('007')).toBe('7')
  })
  it('formats rupees', () => expect(formatINR(24850)).toBe('₹24,850'))
})

describe('parseDuration', () => {
  it.each([
    ['1h 30m', 90],
    ['1h30m', 90],
    ['90m', 90],
    ['90', 90],
    ['1.5h', 90],
    ['2 hrs', 120],
    ['2h', 120],
    ['45 min', 45],
    ['45 mins', 45],
    ['1:05', 65],
    [' 3H 15M ', 195],
  ])('%s → %i', (input, expected) => expect(parseDuration(input)).toBe(expected))

  it.each(['', '0', '0m', 'abc', 'h', 'm', '-30', '25h', '1:75', '30s'])('rejects %j', (input) =>
    expect(parseDuration(input)).toBeNull(),
  )

  it('formats', () => {
    expect(formatDuration(195)).toBe('3h 15m')
    expect(formatDuration(40)).toBe('40m')
    expect(formatDuration(120)).toBe('2h')
    expect(formatDuration(0)).toBe('0m')
  })
})

describe('dates', () => {
  it('builds keys from local time', () => {
    const d = new Date(2026, 8, 30, 23, 59)
    expect(dayKey(d)).toBe('30/09/2026')
    expect(timeOfDay(d)).toBe('23:59')
    expect(sheetName('Expenses', d)).toBe('Sep 2026 - Expenses')
    expect(sheetName('Study', new Date(2026, 9, 1, 0, 0))).toBe('Oct 2026 - Study')
    expect(sheetName('Expenses', new Date(2027, 0, 1))).toBe('Jan 2027 - Expenses')
  })
  it('normalises date cells', () => {
    expect(normaliseDateCell('30/09/2026')).toBe('30/09/2026')
    expect(normaliseDateCell("'1/9/2026")).toBe('01/09/2026')
    expect(normaliseDateCell(46295)).toBe('30/09/2026') // Excel serial
    expect(normaliseDateCell('Date')).toBeNull()
    expect(normaliseDateCell('')).toBeNull()
  })
})
