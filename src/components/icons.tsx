const base = {
  viewBox: '0 0 24 24',
  fill: 'none',
  stroke: 'currentColor',
  strokeWidth: 1.75,
  strokeLinecap: 'round' as const,
  strokeLinejoin: 'round' as const,
};

type Props = { size?: number };

export const ChevronRight = ({ size = 14 }: Props) => (
  <svg {...base} width={size} height={size} aria-hidden>
    <path d="m9 18 6-6-6-6" />
  </svg>
);

export const Trash = ({ size = 16 }: Props) => (
  <svg {...base} width={size} height={size} aria-hidden>
    <path d="M3 6h18M8 6V4h8v2m-9 0 1 14h8l1-14" />
  </svg>
);

export const Upload = ({ size = 22 }: Props) => (
  <svg {...base} width={size} height={size} aria-hidden>
    <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4M7 9l5-5 5 5M12 4v12" />
  </svg>
);

export const Download = ({ size = 17 }: Props) => (
  <svg {...base} width={size} height={size} aria-hidden>
    <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4M7 10l5 5 5-5M12 15V3" />
  </svg>
);

export const Shield = ({ size = 13 }: Props) => (
  <svg {...base} width={size} height={size} aria-hidden>
    <path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10Z" />
  </svg>
);

export const Search = ({ size = 16 }: Props) => (
  <svg {...base} width={size} height={size} aria-hidden>
    <circle cx="11" cy="11" r="7" />
    <path d="m20 20-3.5-3.5" />
  </svg>
);

export const Close = ({ size = 14 }: Props) => (
  <svg {...base} width={size} height={size} aria-hidden>
    <path d="M18 6 6 18M6 6l12 12" />
  </svg>
);

/** Spreadsheet glyph used as the per-file avatar. */
export const SheetIcon = ({ size = 18 }: Props) => (
  <svg {...base} width={size} height={size} aria-hidden>
    <rect x="3" y="3" width="18" height="18" rx="2.5" />
    <path d="M3 9h18M3 15h18M9 3v18" />
  </svg>
);

/** Option A — rows stacking into one sheet. */
export const StackIcon = ({ size = 20 }: Props) => (
  <svg {...base} width={size} height={size} aria-hidden>
    <rect x="3" y="3" width="18" height="5" rx="1.5" />
    <rect x="3" y="10.5" width="18" height="5" rx="1.5" />
    <path d="M7 19h10" />
  </svg>
);

/** Option B — separate tabs. */
export const TabsIcon = ({ size = 20 }: Props) => (
  <svg {...base} width={size} height={size} aria-hidden>
    <path d="M3 8V6a1.5 1.5 0 0 1 1.5-1.5H9L10.5 7h9A1.5 1.5 0 0 1 21 8.5V18a1.5 1.5 0 0 1-1.5 1.5h-15A1.5 1.5 0 0 1 3 18Z" />
    <path d="M3 11h18" />
  </svg>
);

export const Check = ({ size = 12 }: Props) => (
  <svg {...base} strokeWidth={3} width={size} height={size} aria-hidden>
    <path d="m4 12 5 5L20 6" />
  </svg>
);

export const Alert = ({ size = 16 }: Props) => (
  <svg {...base} width={size} height={size} aria-hidden>
    <circle cx="12" cy="12" r="9" />
    <path d="M12 7v6M12 16.5v.5" />
  </svg>
);
