export type Theme = 'light' | 'dark'

const KEY = 'daybook:theme'
/** Browser/status-bar colour for each theme; matches --color-paper. */
const CHROME: Record<Theme, string> = { light: '#f5f3ee', dark: '#151412' }

/** The theme index.html applied before first paint: the saved choice, else the system setting. */
export function currentTheme(): Theme {
  return document.documentElement.classList.contains('dark') ? 'dark' : 'light'
}

export function applyTheme(theme: Theme) {
  document.documentElement.classList.toggle('dark', theme === 'dark')
  document.querySelector('meta[name="theme-color"]')?.setAttribute('content', CHROME[theme])
  try {
    localStorage.setItem(KEY, theme)
  } catch {
    /* storage unavailable; the choice lasts until reload */
  }
}
