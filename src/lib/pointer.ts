/**
 * Autofocus only helps with a keyboard/mouse. On phones a programmatic focus can't open the
 * keyboard but still counts as "typing", which would hide the tab bar for nothing.
 */
export const hasFinePointer = () => window.matchMedia('(pointer: fine)').matches

/** After a save: keep typing on desktop; on a phone, close the keyboard so the result is visible. */
export function focusAfterSave(el: HTMLElement | null) {
  if (hasFinePointer()) el?.focus({ preventScroll: true })
  else if (document.activeElement instanceof HTMLElement) document.activeElement.blur()
}
