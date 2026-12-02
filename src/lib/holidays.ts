// Gesetzliche Feiertage in Deutschland, bundesweit und je Bundesland.

export const STATES = {
  BW: 'Baden-Württemberg',
  BY: 'Bayern',
  BE: 'Berlin',
  BB: 'Brandenburg',
  HB: 'Bremen',
  HH: 'Hamburg',
  HE: 'Hessen',
  MV: 'Mecklenburg-Vorpommern',
  NI: 'Niedersachsen',
  NW: 'Nordrhein-Westfalen',
  RP: 'Rheinland-Pfalz',
  SL: 'Saarland',
  SN: 'Sachsen',
  ST: 'Sachsen-Anhalt',
  SH: 'Schleswig-Holstein',
  TH: 'Thüringen',
} as const;
export type StateCode = keyof typeof STATES;

const pad = (n: number) => String(n).padStart(2, '0');
const iso = (d: Date) => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;

/** Ostersonntag (Gauß/Anonymous Gregorian algorithm). */
export function easterSunday(year: number): Date {
  const a = year % 19;
  const b = Math.floor(year / 100);
  const c = year % 100;
  const d = Math.floor(b / 4);
  const e = b % 4;
  const f = Math.floor((b + 8) / 25);
  const g = Math.floor((b - f + 1) / 3);
  const h = (19 * a + b - d - g + 15) % 30;
  const i = Math.floor(c / 4);
  const k = c % 4;
  const l = (32 + 2 * e + 2 * i - h - k) % 7;
  const m = Math.floor((a + 11 * h + 22 * l) / 451);
  const month = Math.floor((h + l - 7 * m + 114) / 31);
  const day = ((h + l - 7 * m + 114) % 31) + 1;
  return new Date(year, month - 1, day);
}

/** Feiertage eines Jahres als Map Datum -> Name. Ohne Bundesland nur die bundesweiten. */
export function holidaysForYear(year: number, state: StateCode | '' = ''): Map<string, string> {
  const easter = easterSunday(year);
  const rel = (days: number) => iso(new Date(year, easter.getMonth(), easter.getDate() + days));
  const fix = (m: number, d: number) => `${year}-${pad(m)}-${pad(d)}`;
  const list: [string, string, StateCode[] | null][] = [
    [fix(1, 1), 'Neujahr', null],
    [fix(1, 6), 'Heilige Drei Könige', ['BW', 'BY', 'ST']],
    [fix(3, 8), 'Internationaler Frauentag', year >= 2023 ? ['BE', 'MV'] : ['BE']],
    [rel(-2), 'Karfreitag', null],
    [rel(1), 'Ostermontag', null],
    [fix(5, 1), 'Tag der Arbeit', null],
    [rel(39), 'Christi Himmelfahrt', null],
    [rel(50), 'Pfingstmontag', null],
    [rel(60), 'Fronleichnam', ['BW', 'BY', 'HE', 'NW', 'RP', 'SL']],
    [fix(8, 15), 'Mariä Himmelfahrt', ['SL']],
    [fix(9, 20), 'Weltkindertag', ['TH']],
    [fix(10, 3), 'Tag der Deutschen Einheit', null],
    [fix(10, 31), 'Reformationstag', ['BB', 'HB', 'HH', 'MV', 'NI', 'SN', 'ST', 'SH', 'TH']],
    [fix(11, 1), 'Allerheiligen', ['BW', 'BY', 'NW', 'RP', 'SL']],
    [bussUndBettag(year), 'Buß- und Bettag', ['SN']],
    [fix(12, 25), '1. Weihnachtstag', null],
    [fix(12, 26), '2. Weihnachtstag', null],
  ];
  const out = new Map<string, string>();
  for (const [date, name, states] of list) if (!states || (state && states.includes(state))) out.set(date, name);
  return out;
}

/** Mittwoch vor dem 23. November. */
function bussUndBettag(year: number): string {
  const d = new Date(year, 10, 22);
  while (d.getDay() !== 3) d.setDate(d.getDate() - 1);
  return iso(d);
}

const cache = new Map<string, Map<string, string>>();

/** Name des Feiertags oder undefined. */
export function holidayName(date: string, state: StateCode | ''): string | undefined {
  const year = Number(date.slice(0, 4));
  const key = `${year}-${state}`;
  let m = cache.get(key);
  if (!m) {
    m = holidaysForYear(year, state);
    cache.set(key, m);
  }
  return m.get(date);
}
