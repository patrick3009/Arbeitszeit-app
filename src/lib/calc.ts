import type { WorkEntry } from './types';

export function toMinutes(hhmm: string): number {
  const [h, m] = hhmm.split(':').map(Number);
  return h * 60 + m;
}

/** Netto-Arbeitszeit in Minuten. Ende vor Beginn heißt: über Mitternacht. */
export function workMinutes(e: Pick<WorkEntry, 'start' | 'end' | 'breakMinutes'>): number {
  if (!e.end) return 0;
  let diff = toMinutes(e.end) - toMinutes(e.start);
  if (diff < 0) diff += 24 * 60;
  return Math.max(0, diff - (e.breakMinutes || 0));
}

export function formatDuration(minutes: number): string {
  const sign = minutes < 0 ? '-' : '';
  const m = Math.abs(Math.round(minutes));
  return `${sign}${Math.floor(m / 60)}:${String(m % 60).padStart(2, '0')} h`;
}

export function formatEuro(cents: number): string {
  return (cents / 100).toLocaleString('de-DE', { style: 'currency', currency: 'EUR' });
}

/** "12,50" oder "12.50" -> 1250 */
export function parseEuro(input: string): number | null {
  const s = input.trim().replace(/\s|€/g, '');
  if (!s) return null;
  const normalized = s.includes(',') ? s.replace(/\./g, '').replace(',', '.') : s;
  const n = Number(normalized);
  if (!Number.isFinite(n) || n < 0) return null;
  return Math.round(n * 100);
}

export function pad(n: number): string {
  return String(n).padStart(2, '0');
}

export function todayISO(d = new Date()): string {
  return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
}

export function nowHHMM(d = new Date()): string {
  return `${pad(d.getHours())}:${pad(d.getMinutes())}`;
}

export function monthRange(year: number, month: number): { from: string; to: string } {
  const last = new Date(year, month, 0).getDate();
  return { from: `${year}-${pad(month)}-01`, to: `${year}-${pad(month)}-${pad(last)}` };
}

export function formatDateDE(iso: string): string {
  const [y, m, d] = iso.split('-');
  return `${d}.${m}.${y}`;
}

const WEEKDAYS = ['So', 'Mo', 'Di', 'Mi', 'Do', 'Fr', 'Sa'];
export function weekdayDE(iso: string): string {
  const [y, m, d] = iso.split('-').map(Number);
  return WEEKDAYS[new Date(y, m - 1, d).getDay()];
}

export function inRange(date: string, from: string, to: string): boolean {
  return date >= from && date <= to;
}

export interface DaySummary {
  date: string;
  start: string; // frühester Beginn
  end: string; // spätestes Ende
  breakMinutes: number;
  workMinutes: number; // netto, Summe aller Einträge
  spanMinutes: number; // Beginn bis Ende, für die Spesen-Grenze
  cities: string;
  fueled: boolean;
  fuelLiters: number;
  notes: string;
  entries: WorkEntry[];
}

/** Fasst abgeschlossene Einträge pro Tag zusammen (laufende werden ignoriert). */
export function summarizeDays(entries: WorkEntry[]): DaySummary[] {
  const byDay = new Map<string, WorkEntry[]>();
  for (const e of entries) {
    if (!e.end) continue;
    byDay.set(e.date, [...(byDay.get(e.date) ?? []), e]);
  }
  const uniq = (xs: string[]) => [...new Set(xs.flatMap((x) => x.split(/\s*[,;]\s*/)).map((x) => x.trim()).filter(Boolean))];
  return [...byDay.entries()]
    .sort(([a], [b]) => a.localeCompare(b))
    .map(([date, list]) => {
      let minStart = Infinity;
      let maxEnd = -Infinity;
      for (const e of list) {
        const s = toMinutes(e.start);
        let en = toMinutes(e.end!);
        if (en < s) en += 1440;
        minStart = Math.min(minStart, s);
        maxEnd = Math.max(maxEnd, en);
      }
      const fmt = (m: number) => `${pad(Math.floor((m % 1440) / 60))}:${pad(m % 60)}`;
      return {
        date,
        start: fmt(minStart),
        end: fmt(maxEnd),
        breakMinutes: list.reduce((s, e) => s + (e.breakMinutes || 0), 0),
        workMinutes: list.reduce((s, e) => s + workMinutes(e), 0),
        spanMinutes: maxEnd - minStart,
        cities: uniq(list.map((e) => e.cities)).join(', '),
        fueled: list.some((e) => e.fueled),
        fuelLiters: Math.round(list.reduce((s, e) => s + (e.fueled ? e.fuelLiters ?? 0 : 0), 0) * 100) / 100,
        notes: list.map((e) => e.note).filter(Boolean).join('; '),
        entries: list,
      };
    });
}

export function qualifiesForAllowance(day: Pick<DaySummary, 'spanMinutes'>, minHours: number): boolean {
  return day.spanMinutes >= minHours * 60;
}

export function parseNumberDE(input: string): number | null {
  const s = input.trim().replace(',', '.');
  if (!s) return null;
  const n = Number(s);
  return Number.isFinite(n) && n >= 0 ? n : null;
}

/** Alle Tage von bis (einschließlich) als YYYY-MM-DD. */
export function listDates(from: string, to: string): string[] {
  const out: string[] = [];
  const [y, m, d] = from.split('-').map(Number);
  for (let dt = new Date(y, m - 1, d); todayISO(dt) <= to; dt = new Date(dt.getFullYear(), dt.getMonth(), dt.getDate() + 1)) {
    out.push(todayISO(dt));
    if (out.length > 3700) break;
  }
  return out;
}

export function isWeekend(iso: string): boolean {
  const [y, m, d] = iso.split('-').map(Number);
  const wd = new Date(y, m - 1, d).getDay();
  return wd === 0 || wd === 6;
}

const WEEKDAYS_LONG = ['Sonntag', 'Montag', 'Dienstag', 'Mittwoch', 'Donnerstag', 'Freitag', 'Samstag'];
export function weekdayLongDE(iso: string): string {
  const [y, m, d] = iso.split('-').map(Number);
  return WEEKDAYS_LONG[new Date(y, m - 1, d).getDay()];
}
