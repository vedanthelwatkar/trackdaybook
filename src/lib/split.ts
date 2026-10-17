import { cleanNames, equalShare } from '../services/expenses'
import { formatINR, parseAmount, roundMoney } from './money'

/** One person an expense is split with, as typed in the form. */
export interface Person {
  name: string
  repaid: boolean
  /** "dd/mm/yyyy" they paid you back, kept through an edit. */
  repaidOn?: string
  /** Their share as typed, when not split equally. */
  share?: string
}

export interface SplitDraft {
  on: boolean
  /** Split equally (the default), or by the amounts typed for each person. */
  equal: boolean
  people: Person[]
  /** A name typed but not added yet. */
  pending: string
  /** Your own share as typed when not split equally; blank means whatever is left. */
  mine: string
}

export interface SplitPlan {
  /** Who to save it as split with (empty: not split). `share` is set when not split equally. */
  people: { name: string; repaid: boolean; repaidOn?: string; share?: number }[]
  /** Why it can't be saved yet, or null. */
  issue: string | null
  /** Your share, when it can be worked out. */
  mine: number | null
  /** Each person's share, when split equally. */
  each: number | null
  /** What's still to come back. */
  back: number
}

const isZero = (s: string) => /^\s*0+(\.0*)?\s*$/.test(s)

/** What the split part of the form adds up to, and what's missing before it can be saved. */
export function planSplit(d: SplitDraft, amount: number | null): SplitPlan {
  const none: SplitPlan = { people: [], issue: null, mine: null, each: null, back: 0 }
  if (!d.on) return none

  if (d.equal) {
    // A name typed but not added yet counts too.
    const people = cleanNames([...d.people, { name: d.pending, repaid: false }]).map(({ name, repaid, repaidOn }) => ({ name, repaid, ...(repaidOn ? { repaidOn } : {}) }))
    if (people.length === 0) return none
    const each = amount === null ? null : equalShare(amount, people.length)
    return {
      people,
      issue: null,
      each,
      mine: amount === null || each === null ? null : roundMoney(amount - each * people.length),
      back: each === null ? 0 : roundMoney(people.filter((p) => !p.repaid).length * each),
    }
  }

  const people = cleanNames(d.people).map((p) => ({ name: p.name, repaid: p.repaid, repaidOn: p.repaidOn, share: parseAmount(p.share ?? '') }))
  const back = roundMoney(people.filter((p) => !p.repaid).reduce((a, p) => a + (p.share ?? 0), 0))
  const plan = (issue: string | null, mine: number | null): SplitPlan => ({
    people: people.map((p) => ({ name: p.name, repaid: p.repaid, ...(p.repaidOn ? { repaidOn: p.repaidOn } : {}), share: p.share ?? 0 })),
    issue,
    mine,
    each: null,
    back,
  })
  if (d.pending.trim()) return plan(`Tap Add to include ${d.pending.trim()}.`, null)
  if (people.length === 0) return none
  const missing = people.find((p) => p.share === null)
  if (missing) return plan(`Enter ${missing.name}’s share.`, null)

  const theirs = roundMoney(people.reduce((a, p) => a + p.share!, 0))
  const typedMine = d.mine.trim() === '' ? null : isZero(d.mine) ? 0 : parseAmount(d.mine)
  if (d.mine.trim() !== '' && typedMine === null) return plan('Enter your share, or leave it blank for what’s left.', null)
  if (amount === null) return plan(null, typedMine)
  if (theirs > amount) return plan(`Their shares add up to ${formatINR(theirs)}, more than ${formatINR(amount)}.`, null)
  const mine = typedMine ?? roundMoney(amount - theirs)
  if (Math.abs(theirs + mine - amount) > 0.001) return plan(`The shares add up to ${formatINR(roundMoney(theirs + mine))}, not ${formatINR(amount)}.`, mine)
  return plan(null, mine)
}

