import type { SVGProps } from "react";
const P: Record<string, string> = {
  check: "M4 12.5l5 5L20 6.5", x: "M6 6l12 12M18 6L6 18", warn: "M12 4l9.5 16h-19zM12 10v5M12 17.5v.5",
  info: "M12 11v6M12 7.5v.5M12 3a9 9 0 100 18 9 9 0 000-18z", error: "M12 3a9 9 0 100 18 9 9 0 000-18zM9 9l6 6M15 9l-6 6",
  upload: "M12 16V4M7 9l5-5 5 5M4 17v3h16v-3", file: "M7 3h7l5 5v13H7zM14 3v5h5", sheet: "M4 5h16v14H4zM4 10h16M4 15h16M10 5v14",
  chevron: "M9 6l6 6-6 6", chevdown: "M6 9l6 6 6-6", lock: "M6 11h12v9H6zM8.5 11V8a3.5 3.5 0 017 0v3", download: "M12 4v12M7 11l5 5 5-5M4 20h16",
  link: "M10 14a4 4 0 005.7 0l3-3a4 4 0 00-5.7-5.7l-1 1M14 10a4 4 0 00-5.7 0l-3 3a4 4 0 005.7 5.7l1-1", trash: "M5 7h14M10 7V4h4v3M7 7l1 13h8l1-13",
  plus: "M12 5v14M5 12h14", refresh: "M20 11a8 8 0 10-2.3 5.7M20 4v7h-7", table: "M4 5h16v14H4zM4 10h16M10 5v14", db: "M5 6c0-1.7 3.1-3 7-3s7 1.3 7 3-3.1 3-7 3-7-1.3-7-3zM5 6v12c0 1.7 3.1 3 7 3s7-1.3 7-3V6M5 12c0 1.7 3.1 3 7 3s7-1.3 7-3",
};
export function Icon({ name, size = 16, ...rest }: { name: keyof typeof P | string; size?: number } & SVGProps<SVGSVGElement>) {
  return (
    <svg width={size} height={size} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth={2} strokeLinecap="round" strokeLinejoin="round" aria-hidden="true" {...rest}>
      <path d={P[name] ?? ""} />
    </svg>
  );
}
