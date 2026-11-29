import type { AppKind } from '@office-zero/engine-client';

/** The Office Zero mark: a ring "zero" in three arcs, one per application. */
export function Logo({ size = 32, title = 'Office Zero' }: { size?: number; title?: string }) {
  const arc = {
    cx: 16,
    cy: 16,
    r: 7.5,
    fill: 'none',
    strokeWidth: 4.2,
    strokeDasharray: '13.2 33.92',
  };
  return (
    <svg width={size} height={size} viewBox="0 0 32 32" role="img" aria-label={title}>
      <rect width="32" height="32" rx="8" fill="var(--oz-logo-bg)" />
      <circle {...arc} stroke="var(--oz-logo-writer)" transform="rotate(-84 16 16)" />
      <circle {...arc} stroke="var(--oz-logo-sheets)" transform="rotate(36 16 16)" />
      <circle {...arc} stroke="var(--oz-logo-slides)" transform="rotate(156 16 16)" />
    </svg>
  );
}

const GLYPHS: Record<AppKind, { stroke: string; fill?: string }> = {
  writer: { stroke: 'M6 7h12M6 12h12M6 17h7' },
  sheets: { stroke: 'M5 5h14v14H5zM12 5v14M5 12h14', fill: 'M5 5h7v7H5z' },
  slides: { stroke: 'M4 6h16v10H4zM12 16v4M8 20h8' },
};

/** An application's tile: its glyph in white on its accent colour. */
export function AppTile({ kind, size = 28 }: { kind: AppKind; size?: number }) {
  const glyph = GLYPHS[kind];
  const inner = Math.round(size * 0.6);
  return (
    <span
      aria-hidden="true"
      style={{
        display: 'inline-flex',
        alignItems: 'center',
        justifyContent: 'center',
        flex: `0 0 ${size}px`,
        width: size,
        height: size,
        borderRadius: Math.round(size * 0.24),
        background: `var(--oz-${kind})`,
      }}
    >
      <svg width={inner} height={inner} viewBox="0 0 24 24">
        <path
          d={glyph.stroke}
          fill="none"
          stroke="#fff"
          strokeWidth="2"
          strokeLinecap="round"
          strokeLinejoin="round"
        />
        {glyph.fill ? <path d={glyph.fill} fill="#fff" /> : null}
      </svg>
    </span>
  );
}
