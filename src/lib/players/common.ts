/** Shared maths and types for the player automation pages (Delhivery, Xpressbees, …). */

export type Source = "expert" | "model" | "input" | "trend" | "carried" | "formula" | "blank";

export interface OutputRow {
  row: number;
  parId: number | null;
  name: string;
  parent: string | null;
  unit: string | null;
  format: string;
  source: Source;
  note: string;
  value: number | null;
  prev: number | null;
  yearAgo: number | null;
}

export interface Check {
  level: "ok" | "warn" | "block";
  title: string;
  detail: string;
}

export function regressThroughOrigin(x: number[], y: number[]) {
  const sxy = x.reduce((a, xi, i) => a + xi * y[i], 0);
  const sxx = x.reduce((a, xi) => a + xi * xi, 0);
  const n = x.length;
  if (!n) return { beta: 0, corr: 0 };
  const mx = x.reduce((a, b) => a + b, 0) / n;
  const my = y.reduce((a, b) => a + b, 0) / n;
  const cov = x.reduce((a, xi, i) => a + (xi - mx) * (y[i] - my), 0);
  const vx = x.reduce((a, xi) => a + (xi - mx) ** 2, 0);
  const vy = y.reduce((a, yi) => a + (yi - my) ** 2, 0);
  return { beta: sxx ? sxy / sxx : 0, corr: vx && vy ? cov / Math.sqrt(vx * vy) : 0 };
}

/** OLS with two regressors, no intercept: y = a·x1 + b·x2. */
export function ols2(x1: number[], x2: number[], y: number[]): [number, number] {
  let s11 = 0, s12 = 0, s22 = 0, s1y = 0, s2y = 0;
  for (let i = 0; i < y.length; i++) {
    s11 += x1[i] * x1[i];
    s12 += x1[i] * x2[i];
    s22 += x2[i] * x2[i];
    s1y += x1[i] * y[i];
    s2y += x2[i] * y[i];
  }
  const det = s11 * s22 - s12 * s12;
  if (!det) return [0, 0];
  return [(s1y * s22 - s2y * s12) / det, (s2y * s11 - s1y * s12) / det];
}

/** Least-squares slope per step of an evenly spaced series. */
export function slope(values: number[]) {
  const n = values.length;
  if (n < 2) return 0;
  const mx = (n - 1) / 2;
  const my = values.reduce((a, b) => a + b, 0) / n;
  let num = 0, den = 0;
  values.forEach((y, i) => {
    num += (i - mx) * (y - my);
    den += (i - mx) ** 2;
  });
  return den ? num / den : 0;
}

export function median(values: number[]) {
  if (!values.length) return 0;
  const s = [...values].sort((a, b) => a - b);
  const m = Math.floor(s.length / 2);
  return s.length % 2 ? s[m] : (s[m - 1] + s[m]) / 2;
}

export function daysIn(month: string) {
  const [y, m] = month.split("-").map(Number);
  return new Date(Date.UTC(y, m, 0)).getUTCDate();
}

export function range(values: number[]) {
  return { min: Math.min(...values), max: Math.max(...values) };
}

export const pct = (v: number, d = 1) => `${(v * 100).toFixed(d)}%`;
export const pp = (v: number, d = 2) => `${v >= 0 ? "+" : ""}${(v * 100).toFixed(d)} pp`;
