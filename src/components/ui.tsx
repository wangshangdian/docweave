import type { ReactNode, SVGProps } from 'react';

/* ---------- 图标（线性、1.75 描边） ---------- */
function Svg({ children, ...p }: SVGProps<SVGSVGElement> & { children: ReactNode }) {
  return (
    <svg
      viewBox="0 0 24 24"
      width="18"
      height="18"
      fill="none"
      stroke="currentColor"
      strokeWidth={1.75}
      strokeLinecap="round"
      strokeLinejoin="round"
      aria-hidden="true"
      focusable="false"
      {...p}
    >
      {children}
    </svg>
  );
}
type IconProps = SVGProps<SVGSVGElement>;
export const IconCheck = (p: IconProps) => (
  <Svg {...p}>
    <path d="M5 12.5l4.5 4.5L19 7.5" />
  </Svg>
);
export const IconX = (p: IconProps) => (
  <Svg {...p}>
    <path d="M6 6l12 12M18 6L6 18" />
  </Svg>
);
export const IconUndo = (p: IconProps) => (
  <Svg {...p}>
    <path d="M9 14L4 9l5-5" />
    <path d="M4 9h10a6 6 0 010 12h-3" />
  </Svg>
);
export const IconUp = (p: IconProps) => (
  <Svg {...p}>
    <path d="M6 15l6-6 6 6" />
  </Svg>
);
export const IconDown = (p: IconProps) => (
  <Svg {...p}>
    <path d="M6 9l6 6 6-6" />
  </Svg>
);
export const IconLeft = (p: IconProps) => (
  <Svg {...p}>
    <path d="M15 6l-6 6 6 6" />
  </Svg>
);
export const IconRight = (p: IconProps) => (
  <Svg {...p}>
    <path d="M9 6l6 6-6 6" />
  </Svg>
);
export const IconDownload = (p: IconProps) => (
  <Svg {...p}>
    <path d="M12 4v11M7 10.5l5 5 5-5M5 20h14" />
  </Svg>
);
export const IconCopy = (p: IconProps) => (
  <Svg {...p}>
    <rect x="9" y="9" width="11" height="11" rx="2" />
    <path d="M5 15V6a2 2 0 012-2h9" />
  </Svg>
);
export const IconDoc = (p: IconProps) => (
  <Svg {...p}>
    <path d="M14 3H7a2 2 0 00-2 2v14a2 2 0 002 2h10a2 2 0 002-2V8z" />
    <path d="M14 3v5h5M9 13h6M9 17h4" />
  </Svg>
);
export const IconUpload = (p: IconProps) => (
  <Svg {...p}>
    <path d="M12 16V5M7 9.5l5-5 5 5M5 20h14" />
  </Svg>
);

/* ---------- 品牌印章 ---------- */
export function Seal({ size = 32 }: { size?: number }) {
  return (
    <span
      aria-hidden="true"
      className="inline-grid shrink-0 place-items-center rounded-[5px] bg-seal font-serif font-bold leading-none text-paper"
      style={{ width: size, height: size, fontSize: size * 0.56 }}
    >
      合
    </span>
  );
}

/* ---------- 按钮样式 ---------- */
const base =
  'inline-flex shrink-0 items-center justify-center gap-1.5 whitespace-nowrap rounded-md font-medium transition-colors disabled:opacity-45';
export const btn = {
  primary: `${base} h-10 bg-ink px-4 text-sm text-paper hover:bg-ink-2`,
  secondary: `${base} h-10 border border-line-2 bg-paper px-4 text-sm text-ink hover:bg-desk`,
  quiet: `${base} h-9 px-2.5 text-sm text-ink-2 hover:bg-desk-2 hover:text-ink`,
  accept: `${base} h-9 bg-pine px-3 text-sm text-white hover:bg-pine-ink`,
  reject: `${base} h-9 border border-seal/45 bg-paper px-3 text-sm text-seal-ink hover:bg-seal-bg`,
  icon: `${base} h-9 w-9 border border-line-2 bg-paper text-ink hover:bg-desk`,
};
