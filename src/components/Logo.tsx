/**
 * The Daybook mark: one day as a disc, split between money spent (the solid sienna half)
 * and time studied (the clock hand on the paper half).
 */
export function LogoMark({ size = 28, className = '' }: { size?: number; className?: string }) {
  return (
    <svg width={size} height={size} viewBox="0 0 64 64" aria-hidden="true" className={className}>
      <rect x="0.5" y="0.5" width="63" height="63" rx="14.5" fill="#1C1B18" style={{ stroke: 'var(--logo-edge)' }} />
      <path d="M32 13a19 19 0 0 0 0 38Z" fill="#C4623A" />
      <path d="M32 13a19 19 0 0 1 0 38Z" fill="#F5F3EE" />
      <path d="M32 32 41.5 22.5" stroke="#1C1B18" strokeWidth="3.6" strokeLinecap="round" />
      <circle cx="32" cy="32" r="2.6" fill="#1C1B18" />
    </svg>
  )
}
