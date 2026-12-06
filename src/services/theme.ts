/*
FILE:      src/services/theme.ts
CREATED:   2026-12-06 08:37 +03
TASK:      #2225
AUTHOR:    M Alhassoun
WHAT:      Follows the Office theme (Office.context.officeTheme) in the task pane.
WHY:       Excel can be Black or Dark Gray; the pane must not stay white inside it.
USAGE:     applyOfficeTheme() at load and when the pane regains focus (Excel has no theme-changed event;
           OfficeThemeChanged exists only for Outlook, Mailbox 1.14).
DEPENDS:   Office.js officeTheme (Excel on web, Windows, Mac, iOS). Without it the light look stays.
SOURCE:    https://learn.microsoft.com/en-us/javascript/api/office/office.officetheme
*/

/* global document, Office */

export interface OfficeThemeLike {
  isDarkTheme?: boolean;
  bodyBackgroundColor?: string;
  bodyForegroundColor?: string;
  controlBackgroundColor?: string;
  controlForegroundColor?: string;
}

function rgb(hex: string): [number, number, number] | null {
  const m = /^#([0-9a-f]{6})$/i.exec(hex || "");
  if (!m) return null;
  const n = parseInt(m[1], 16);
  return [(n >> 16) & 255, (n >> 8) & 255, n & 255];
}

function luminance(hex: string): number {
  const c = rgb(hex);
  if (!c) return 1;
  const [r, g, b] = c.map((v) => {
    const s = v / 255;
    return s <= 0.03928 ? s / 12.92 : Math.pow((s + 0.055) / 1.055, 2.4);
  });
  return 0.2126 * r + 0.7152 * g + 0.0722 * b;
}

export function contrastRatio(a: string, b: string): number {
  const la = luminance(a);
  const lb = luminance(b);
  return (Math.max(la, lb) + 0.05) / (Math.min(la, lb) + 0.05);
}

/** CSS custom properties to set for a theme; empty object = keep the light defaults. */
export function themeVars(theme: OfficeThemeLike | undefined): {
  dark: boolean;
  vars: Record<string, string>;
} {
  if (!theme) return { dark: false, vars: {} };
  const bg = theme.bodyBackgroundColor || "";
  const dark =
    typeof theme.isDarkTheme === "boolean" ? theme.isDarkTheme : !!rgb(bg) && luminance(bg) < 0.18;
  if (!dark) return { dark: false, vars: {} };
  const vars: Record<string, string> = {};
  const fg = theme.bodyForegroundColor || "";
  // Host colours are used only when they read well together; else our own dark values apply.
  if (rgb(bg) && rgb(fg) && contrastRatio(bg, fg) >= 4.5) {
    vars["--kwt-bg"] = bg;
    vars["--kwt-text"] = fg;
  }
  const cbg = theme.controlBackgroundColor || "";
  const cfg = theme.controlForegroundColor || "";
  if (rgb(cbg) && rgb(cfg) && contrastRatio(cbg, cfg) >= 4.5) {
    vars["--kwt-input-bg"] = cbg;
    vars["--kwt-input-text"] = cfg;
  }
  return { dark: true, vars };
}

const MANAGED = ["--kwt-bg", "--kwt-text", "--kwt-input-bg", "--kwt-input-text"];

export function applyOfficeTheme(): void {
  let theme: OfficeThemeLike | undefined;
  try {
    theme = Office.context.officeTheme as OfficeThemeLike | undefined;
  } catch {
    theme = undefined;
  }
  const { dark, vars } = themeVars(theme);
  const root = document.documentElement;
  root.classList.toggle("kwt-dark", dark);
  MANAGED.forEach((k) => root.style.removeProperty(k));
  Object.keys(vars).forEach((k) => root.style.setProperty(k, vars[k]));
}
