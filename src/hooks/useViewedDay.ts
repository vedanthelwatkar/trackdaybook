import { useMemo } from 'react'
import { dayKey, dayWord, fromDayKey, longDate, monthLabel, shortDate } from '../lib/dates'

/**
 * The day the screen shows: today, or the day picked in the form's date pill, so the totals and
 * list below always match where a new entry would go. Labels are worded for that day.
 */
export function useViewedDay(picked: Date | null, today: string, now: Date) {
  const day = picked ? dayKey(picked) : today
  return useMemo(() => {
    const date = fromDayKey(day)
    const word = dayWord(date, now)
    const short = shortDate(date, now)
    const sameMonth = monthLabel(date) === monthLabel(now)
    return {
      day,
      date,
      isToday: day === today,
      /** "Today", "Yesterday", or null for older days. */
      word,
      longLabel: longDate(date),
      monthLabel: sameMonth ? 'This month' : monthLabel(date),
      /** "today", "yesterday" or "on 28 Sep", for "spent …". */
      when: word ? word.toLowerCase() : `on ${short}`,
      /** "Today’s", "Yesterday’s" or "28 Sep’s". */
      possessive: `${word ?? short}’s`,
    }
    // `now` only matters for the wording, which changes at most once a day.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [day, today])
}
