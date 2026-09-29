// Renders the Daybook mark into the PNG/SVG icons the PWA needs, using Playwright's Chromium
// (already a dev dependency) so no image library is required.  Run: node scripts/generate-icons.mjs
import { chromium } from '@playwright/test'
import { writeFileSync } from 'node:fs'

const INK = '#1C1B18'
const SIENNA = '#C4623A'
const PAPER = '#F5F3EE'

/** @param {{ radius: number, scale: number }} o  radius: corner radius (0 = full-bleed); scale: disc size */
const mark = ({ radius, scale }) => {
  const r = 19 * scale
  const hand = 13.4 * scale
  const dx = (hand / Math.SQRT2).toFixed(2)
  return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 64 64">
  <rect width="64" height="64" rx="${radius}" fill="${INK}"/>
  <path d="M32 ${32 - r}a${r} ${r} 0 0 0 0 ${2 * r}Z" fill="${SIENNA}"/>
  <path d="M32 ${32 - r}a${r} ${r} 0 0 1 0 ${2 * r}Z" fill="${PAPER}"/>
  <path d="M32 32l${dx} -${dx}" stroke="${INK}" stroke-width="${(3.6 * scale).toFixed(2)}" stroke-linecap="round"/>
  <circle cx="32" cy="32" r="${(2.6 * scale).toFixed(2)}" fill="${INK}"/>
</svg>`
}

const outputs = [
  // Rounded for browser tabs; iOS and Android apply their own masks to the square ones.
  { file: 'public/icons/icon.svg', svg: mark({ radius: 15, scale: 1 }) },
  { file: 'public/icons/favicon-32.png', size: 32, svg: mark({ radius: 7, scale: 1.12 }) },
  { file: 'public/icons/apple-touch-icon.png', size: 180, svg: mark({ radius: 0, scale: 1 }) },
  { file: 'public/icons/icon-192.png', size: 192, svg: mark({ radius: 0, scale: 1 }) },
  { file: 'public/icons/icon-512.png', size: 512, svg: mark({ radius: 0, scale: 1 }) },
  // Maskable: the disc sits well inside the 80% safe zone.
  { file: 'public/icons/icon-maskable-512.png', size: 512, svg: mark({ radius: 0, scale: 0.8 }) },
]

const browser = await chromium.launch()
const page = await browser.newPage()
for (const o of outputs) {
  if (!o.size) {
    writeFileSync(o.file, o.svg)
    continue
  }
  await page.setViewportSize({ width: o.size, height: o.size })
  await page.setContent(
    `<style>html,body{margin:0;background:transparent}svg{display:block;width:${o.size}px;height:${o.size}px}</style>${o.svg}`,
  )
  await page.screenshot({ path: o.file, omitBackground: true })
}
await browser.close()
console.log(outputs.map((o) => o.file).join('\n'))
