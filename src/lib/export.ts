import type ExcelJSType from 'exceljs';
import { listDates, qualifiesForAllowance, summarizeDays, toMinutes, type DaySummary } from './calc';
import type { WorkEntry } from './types';

export interface ExportInput {
  userName: string;
  from: string;
  to: string;
  work: WorkEntry[];
  allowanceCents: number;
  allowanceMinHours: number;
  hourlyWageCents: number;
  vacationDaysPerYear: number;
  /** Urlaubstage ab dem 1. Januar des ersten exportierten Jahres, für den Resturlaub */
  vacationDates: string[];
}

const MONTHS = ['Januar', 'Februar', 'März', 'April', 'Mai', 'Juni', 'Juli', 'August', 'September', 'Oktober', 'November', 'Dezember'];
const WEEKDAYS = ['Sonntag', 'Montag', 'Dienstag', 'Mittwoch', 'Donnerstag', 'Freitag', 'Samstag'];
const EURO = '#,##0.00 "€"';
const BLUE = 'FF1F4E79';
const LIGHT = 'FFDDEBF7';
const INPUT = 'FFFFF2CC';
const WEEKEND = 'FFEDEDED';
const VACATION = 'FFE2F0D9';

// Zeilen der Tagesspalten (Beschriftung steht in Spalte C)
const ROWS = {
  weekday: 1,
  date: 2,
  start: 3,
  end: 4,
  cities: 5,
  fueled: 6,
  liters: 7,
  hours: 8,
  allowance: 9,
  workdays: 11,
  vacation: 12,
  wage: 13,
} as const;
const LABELS: [number, string][] = [
  [ROWS.weekday, 'Tag'],
  [ROWS.date, 'Datum'],
  [ROWS.start, 'Beginn'],
  [ROWS.end, 'Ende'],
  [ROWS.cities, 'Städte'],
  [ROWS.fueled, 'Getankt'],
  [ROWS.liters, 'Liter'],
  [ROWS.hours, 'Arbeitszeit (h)'],
  [ROWS.allowance, 'Spesen'],
];

// Eingabewerte in Spalte A, auf die die Formeln verweisen
const INFO = { wage: 'A8', allowance: 'A11', minHours: 'A14', vacTotal: 'A17', vacTaken: 'A20', vacRest: 'A23' } as const;
const INFO_ABS = { allowance: '$A$11', minHours: '$A$14' } as const;

const round2 = (n: number) => Math.round(n * 100) / 100;

function excelDate(iso: string): Date {
  const [y, m, d] = iso.split('-').map(Number);
  return new Date(Date.UTC(y, m - 1, d));
}

/** "HH:MM" als Excel-Uhrzeit (Bruchteil eines Tages). */
function excelTime(hhmm: string): number {
  return toMinutes(hhmm) / 1440;
}

function colLetter(n: number): string {
  let s = '';
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

/** Teilt den Zeitraum in Kalendermonate auf. */
export function monthsInRange(from: string, to: string): { key: string; label: string; from: string; to: string }[] {
  const out = [];
  let [y, m] = from.split('-').map(Number);
  for (;;) {
    const key = `${y}-${String(m).padStart(2, '0')}`;
    if (key > to.slice(0, 7)) break;
    const last = new Date(y, m, 0).getDate();
    const mFrom = `${key}-01`;
    const mTo = `${key}-${String(last).padStart(2, '0')}`;
    out.push({ key, label: `${MONTHS[m - 1]} ${y}`, from: mFrom < from ? from : mFrom, to: mTo > to ? to : mTo });
    m++;
    if (m > 12) {
      m = 1;
      y++;
    }
  }
  return out;
}

function addMonthSheet(
  wb: ExcelJSType.Workbook,
  input: ExportInput,
  month: { label: string; from: string; to: string; key: string },
  workDays: DaySummary[],
) {
  const label = month.label;
  const dates = listDates(month.from, month.to);
  const byDate = new Map(workDays.map((d) => [d.date, d]));
  const vacSet = new Set(input.vacationDates);
  const days = workDays;
  const ws = wb.addWorksheet(label, {
    views: [{ state: 'frozen', xSplit: 3 }],
    pageSetup: { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0, paperSize: 9 },
  });
  const border: Partial<ExcelJSType.Borders> = {
    top: { style: 'thin', color: { argb: 'FFBFBFBF' } },
    bottom: { style: 'thin', color: { argb: 'FFBFBFBF' } },
    left: { style: 'thin', color: { argb: 'FFBFBFBF' } },
    right: { style: 'thin', color: { argb: 'FFBFBFBF' } },
  };

  // Spalte A: Name und Informationen
  ws.getColumn(1).width = 24;
  ws.getColumn(2).width = 3;
  ws.getColumn(3).width = 16;
  const info: [string, string | number, string?][] = [
    ['A1', 'Name'],
    ['A2', input.userName],
    ['A4', 'Monat'],
    ['A5', label],
    ['A7', 'Stundenlohn (brutto)'],
    [INFO.wage, input.hourlyWageCents / 100, EURO],
    ['A10', 'Spesen pro Tag'],
    [INFO.allowance, input.allowanceCents / 100, EURO],
    ['A13', 'Spesen ab Stunden'],
    [INFO.minHours, input.allowanceMinHours],
    ['A16', 'Urlaubstage gesamt (Jahr)'],
    [INFO.vacTotal, input.vacationDaysPerYear],
    ['A19', `Urlaub genommen bis ${label}`],
    [INFO.vacTaken, input.vacationDates.filter((d) => d.slice(0, 4) === month.key.slice(0, 4) && d <= month.to).length],
    ['A22', 'Resturlaub'],
  ];
  for (const [addr, value, fmt] of info) {
    const c = ws.getCell(addr);
    c.value = value;
    if (fmt) c.numFmt = fmt;
  }
  const rest = ws.getCell(INFO.vacRest);
  rest.value = {
    formula: `${INFO.vacTotal}-${INFO.vacTaken}`,
    result: input.vacationDaysPerYear - (ws.getCell(INFO.vacTaken).value as number),
  };
  rest.font = { bold: true, size: 12 };
  rest.alignment = { horizontal: 'left' };
  ws.getCell(INFO.vacTaken).alignment = { horizontal: 'left' };
  for (const a of ['A1', 'A4', 'A7', 'A10', 'A13', 'A16', 'A19', 'A22']) ws.getCell(a).font = { bold: true, color: { argb: 'FF595959' }, size: 9 };
  for (const a of ['A2', 'A5']) ws.getCell(a).font = { bold: true, size: 12 };
  for (const a of [INFO.wage, INFO.allowance, INFO.minHours, INFO.vacTotal]) {
    ws.getCell(a).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: INPUT } };
    ws.getCell(a).alignment = { horizontal: 'left' };
  }
  ws.getCell(INFO.wage).note = 'Hier ändern, der Lohn rechnet sich neu.';

  // Spalte C: Beschriftungen
  for (const [r, text] of LABELS) {
    const c = ws.getCell(r, 3);
    c.value = text;
    c.font = { bold: true, color: { argb: 'FFFFFFFF' } };
    c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: BLUE } };
    c.border = border;
  }

  // Ab Spalte D: jeder Tag des Monats eine Spalte
  dates.forEach((date, i) => {
    const col = 4 + i;
    const L = colLetter(col);
    const d = byDate.get(date);
    const isVacation = vacSet.has(date) && !d;
    const [y, m, dd] = date.split('-').map(Number);
    const wd = new Date(y, m - 1, dd).getDay();
    ws.getColumn(col).width = 12;
    const set = (row: number, value: ExcelJSType.CellValue, fmt?: string) => {
      const c = ws.getCell(row, col);
      c.value = value;
      if (fmt) c.numFmt = fmt;
      c.alignment = { horizontal: 'center', vertical: 'middle', wrapText: row === ROWS.cities };
      c.border = border;
      return c;
    };
    set(ROWS.weekday, WEEKDAYS[wd]).font = { bold: true };
    set(ROWS.date, excelDate(date), 'dd.mm.yyyy').font = { bold: true };
    set(ROWS.start, d ? excelTime(d.start) : null, 'hh:mm');
    set(ROWS.end, d ? excelTime(d.end) : null, 'hh:mm');
    set(ROWS.cities, d ? d.cities : isVacation ? 'Urlaub' : null);
    set(ROWS.fueled, d ? (d.fueled ? 'ja' : 'nein') : null);
    set(ROWS.liters, d?.fueled ? d.fuelLiters : null, '0.00');
    set(ROWS.hours, d ? round2(d.workMinutes / 60) : null, '0.00');
    if (d) {
      // Spesen, wenn zwischen Beginn und Ende mindestens die eingestellten Stunden liegen
      const span = `(${L}${ROWS.end}-${L}${ROWS.start}+(${L}${ROWS.end}<${L}${ROWS.start}))*24`;
      set(
        ROWS.allowance,
        {
          formula: `IF(${span}>=${INFO_ABS.minHours}-0.001,${INFO_ABS.allowance},0)`,
          result: qualifiesForAllowance(d, input.allowanceMinHours) ? input.allowanceCents / 100 : 0,
        },
        EURO,
      );
    } else set(ROWS.allowance, null, EURO);
    const headFill = isVacation ? VACATION : wd === 0 || wd === 6 ? WEEKEND : LIGHT;
    for (const r of [ROWS.weekday, ROWS.date]) ws.getCell(r, col).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: headFill } };
    if (isVacation) ws.getCell(ROWS.cities, col).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: VACATION } };
  });
  ws.getRow(ROWS.cities).height = 30;

  // Letzte Spalte: Gesamt
  const totalCol = 4 + dates.length;
  const T = colLetter(totalCol);
  const firstDay = 'D';
  const lastDay = colLetter(totalCol - 1);
  const anyDay = dates.length > 0;
  const range = (row: number) => `${firstDay}${row}:${lastDay}${row}`;
  ws.getColumn(totalCol).width = 16;
  const totalHours = round2(days.reduce((s, d) => s + round2(d.workMinutes / 60), 0));
  const totalAllowance = days.filter((d) => qualifiesForAllowance(d, input.allowanceMinHours)).length * (input.allowanceCents / 100);
  const totalLiters = round2(days.reduce((s, d) => s + (d.fueled ? d.fuelLiters : 0), 0));
  const tcell = (row: number, value: ExcelJSType.CellValue, fmt?: string) => {
    const c = ws.getCell(row, totalCol);
    c.value = value;
    if (fmt) c.numFmt = fmt;
    c.font = { bold: true };
    c.alignment = { horizontal: 'center' };
    c.border = border;
    c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: LIGHT } };
    return c;
  };
  tcell(ROWS.weekday, 'Gesamt');
  tcell(ROWS.date, null);
  tcell(ROWS.start, null);
  tcell(ROWS.end, null);
  tcell(ROWS.fueled, anyDay ? { formula: `COUNTIF(${range(ROWS.fueled)},"ja")&"x getankt"`, result: `${days.filter((d) => d.fueled).length}x getankt` } : '0x getankt');
  tcell(ROWS.liters, anyDay ? { formula: `SUM(${range(ROWS.liters)})`, result: totalLiters } : 0, '0.00');
  tcell(ROWS.hours, anyDay ? { formula: `SUM(${range(ROWS.hours)})`, result: totalHours } : 0, '0.00');
  tcell(ROWS.allowance, anyDay ? { formula: `SUM(${range(ROWS.allowance)})`, result: totalAllowance } : 0, EURO);

  // Arbeitstage und Lohn unter der Gesamtspalte
  for (const [r, text] of [
    [ROWS.workdays, 'Arbeitstage'],
    [ROWS.vacation, 'Urlaubstage'],
    [ROWS.wage, 'Lohn (brutto)'],
  ] as const) {
    const c = ws.getCell(r, 3);
    c.value = text;
    c.font = { bold: true, color: { argb: 'FFFFFFFF' } };
    c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: BLUE } };
    c.border = border;
  }
  tcell(ROWS.workdays, anyDay ? { formula: `COUNTIF(${range(ROWS.hours)},">0")`, result: days.filter((d) => d.workMinutes > 0).length } : 0);
  const vacInMonth = dates.filter((dt) => vacSet.has(dt) && !byDate.has(dt)).length;
  tcell(ROWS.vacation, anyDay ? { formula: `COUNTIF(${range(ROWS.cities)},"Urlaub")`, result: vacInMonth } : 0);
  tcell(ROWS.cities, null);
  tcell(ROWS.wage, { formula: `${T}${ROWS.hours}*${INFO.wage}`, result: round2(totalHours * (input.hourlyWageCents / 100)) }, EURO);
}

export async function buildWorkbook(input: ExportInput, ExcelJS?: typeof ExcelJSType): Promise<ArrayBuffer> {
  const X = ExcelJS ?? (await import('exceljs')).default;
  const wb = new X.Workbook();
  wb.creator = input.userName || 'Arbeitszeit-App';
  wb.created = new Date();
  wb.calcProperties.fullCalcOnLoad = true;
  const all = summarizeDays(input.work);
  for (const m of monthsInRange(input.from, input.to)) {
    addMonthSheet(wb, input, m, all.filter((d) => d.date >= m.from && d.date <= m.to));
  }
  return (await wb.xlsx.writeBuffer()) as ArrayBuffer;
}

export function exportFileName(userName: string, from: string, to: string, ext = 'xlsx'): string {
  const name = userName.trim().replace(/[^\p{L}\p{N}_-]+/gu, '_');
  return `Arbeitszeit_Spesen_${name ? name + '_' : ''}${from}_bis_${to}.${ext}`;
}
