import type ExcelJSType from 'exceljs';
import { listDates, qualifiesForAllowance, summarizeDays, toMinutes, type DaySummary } from './calc';
import { holidayName, type StateCode } from './holidays';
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
  state: StateCode | '';
}

const MONTHS = ['Januar', 'Februar', 'März', 'April', 'Mai', 'Juni', 'Juli', 'August', 'September', 'Oktober', 'November', 'Dezember'];
const WEEKDAYS = ['Sonntag', 'Montag', 'Dienstag', 'Mittwoch', 'Donnerstag', 'Freitag', 'Samstag'];
const EURO = '#,##0.00 "€"';
const BLUE = 'FF1F4E79';
const LIGHT = 'FFDDEBF7';
const INPUT = 'FFFFF2CC';
const WEEKEND = 'FFEDEDED';
const VACATION = 'FFE2F0D9';
const HOLIDAY = 'FFFCE4D6';

// Zeile 1: Informationen (Beschriftung, Wert, Beschriftung, Wert, ...)
const INFO = {
  name: 'B1',
  month: 'D1',
  wage: 'G1',
  allowance: 'I1',
  minHours: 'K1',
  vacTotal: 'M1',
  vacTaken: 'O1',
  vacRest: 'Q1',
} as const;
const HEADER_ROW = 3;
const FIRST_DAY_ROW = 4;

// Spalten der Tageszeilen
const COLS = [
  { key: 'weekday', header: 'Tag', width: 12 },
  { key: 'date', header: 'Datum', width: 16 },
  { key: 'start', header: 'Beginn', width: 10 },
  { key: 'end', header: 'Ende', width: 10 },
  { key: 'cities', header: 'Städte', width: 30 },
  { key: 'fueled', header: 'Getankt', width: 12 },
  { key: 'liters', header: 'Liter', width: 12 },
  { key: 'hours', header: 'Arbeitszeit (h)', width: 15 },
  { key: 'allowance', header: 'Spesen', width: 13 },
] as const;
type ColKey = (typeof COLS)[number]['key'];
const C = Object.fromEntries(COLS.map((c, i) => [c.key, String.fromCharCode(65 + i)])) as Record<ColKey, string>;

const round2 = (n: number) => Math.round(n * 100) / 100;
const abs = (addr: string) => `$${addr[0]}$${addr.slice(1)}`;

function excelDate(iso: string): Date {
  const [y, m, d] = iso.split('-').map(Number);
  return new Date(Date.UTC(y, m - 1, d));
}

/** "HH:MM" als Excel-Uhrzeit (Bruchteil eines Tages). */
function excelTime(hhmm: string): number {
  return toMinutes(hhmm) / 1440;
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

/** Urlaubstage, die tatsächlich zählen (kein Feiertag). */
export function countedVacation(dates: string[], state: StateCode | ''): string[] {
  return dates.filter((d) => !holidayName(d, state));
}

function addMonthSheet(
  wb: ExcelJSType.Workbook,
  input: ExportInput,
  month: { label: string; from: string; to: string; key: string },
  workDays: DaySummary[],
) {
  const dates = listDates(month.from, month.to);
  const byDate = new Map(workDays.map((d) => [d.date, d]));
  const vacation = countedVacation(input.vacationDates, input.state);
  const vacSet = new Set(vacation);
  const ws = wb.addWorksheet(month.label, {
    views: [{ state: 'frozen', ySplit: HEADER_ROW }],
    pageSetup: { orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 1, paperSize: 9 },
  });
  const border: Partial<ExcelJSType.Borders> = {
    top: { style: 'thin', color: { argb: 'FFBFBFBF' } },
    bottom: { style: 'thin', color: { argb: 'FFBFBFBF' } },
    left: { style: 'thin', color: { argb: 'FFBFBFBF' } },
    right: { style: 'thin', color: { argb: 'FFBFBFBF' } },
  };
  const fill = (argb: string): ExcelJSType.Fill => ({ type: 'pattern', pattern: 'solid', fgColor: { argb } });

  COLS.forEach((c, i) => (ws.getColumn(i + 1).width = c.width));
  for (const col of ['J', 'K', 'L', 'M', 'N', 'O', 'P', 'Q']) ws.getColumn(col).width = 13;

  // Zeile 1: Informationen
  const taken = vacation.filter((d) => d.slice(0, 4) === month.key.slice(0, 4) && d <= month.to).length;
  const info: [string, string, ExcelJSType.CellValue, string?][] = [
    ['A1', 'Name', input.userName],
    ['C1', 'Monat', month.label],
    ['F1', 'Stundenlohn', input.hourlyWageCents / 100, EURO],
    ['H1', 'Spesen/Tag', input.allowanceCents / 100, EURO],
    ['J1', 'Spesen ab Std.', input.allowanceMinHours],
    ['L1', 'Urlaub gesamt', input.vacationDaysPerYear],
    ['N1', 'Urlaub genommen', taken],
    ['P1', 'Resturlaub', { formula: `${INFO.vacTotal}-${INFO.vacTaken}`, result: input.vacationDaysPerYear - taken }],
  ];
  for (const [labelAddr, label, value, fmt] of info) {
    const l = ws.getCell(labelAddr);
    l.value = label;
    l.font = { bold: true, color: { argb: 'FF595959' }, size: 9 };
    l.alignment = { horizontal: 'right', vertical: 'middle' };
    const v = ws.getCell(labelAddr.replace(/^([A-Z])/, (ch) => String.fromCharCode(ch.charCodeAt(0) + 1)));
    v.value = value;
    if (fmt) v.numFmt = fmt;
    v.font = { bold: true };
    v.alignment = { horizontal: 'left', vertical: 'middle' };
  }
  ws.mergeCells('D1:E1');
  for (const a of [INFO.wage, INFO.allowance, INFO.minHours, INFO.vacTotal]) ws.getCell(a).fill = fill(INPUT);
  ws.getCell(INFO.wage).note = 'Hier ändern, der Lohn rechnet sich neu.';
  ws.getRow(1).height = 22;

  // Zeile 3: Spaltenköpfe
  const head = ws.getRow(HEADER_ROW);
  COLS.forEach((c, i) => {
    const cell = head.getCell(i + 1);
    cell.value = c.header;
    cell.font = { bold: true, color: { argb: 'FFFFFFFF' } };
    cell.fill = fill(BLUE);
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    cell.border = border;
  });
  head.height = 20;

  // Ab Zeile 4: jeder Tag des Monats eine Zeile
  dates.forEach((date, i) => {
    const r = FIRST_DAY_ROW + i;
    const d = byDate.get(date);
    const holiday = !d && holidayName(date, input.state);
    const isVacation = !d && !holiday && vacSet.has(date);
    const [y, m, dd] = date.split('-').map(Number);
    const wd = new Date(y, m - 1, dd).getDay();
    const row = ws.getRow(r);
    const set = (key: ColKey, value: ExcelJSType.CellValue, fmt?: string) => {
      const c = row.getCell(C[key]);
      c.value = value;
      if (fmt) c.numFmt = fmt;
      c.alignment = { horizontal: key === 'cities' ? 'left' : 'center', vertical: 'middle' };
      c.border = border;
      return c;
    };
    set('weekday', WEEKDAYS[wd]).font = { bold: true };
    set('date', excelDate(date), 'dd.mm.yyyy');
    set('start', d ? excelTime(d.start) : null, 'hh:mm');
    set('end', d ? excelTime(d.end) : null, 'hh:mm');
    set('cities', d ? d.cities : holiday ? 'Feiertag' : isVacation ? 'Urlaub' : null);
    set('fueled', d ? (d.fueled ? 'ja' : 'nein') : null);
    set('liters', d?.fueled ? d.fuelLiters : null, '0.00');
    set('hours', d ? round2(d.workMinutes / 60) : null, '0.00');
    if (d) {
      // Spesen, wenn zwischen Beginn und Ende mindestens die eingestellten Stunden liegen
      const span = `(${C.end}${r}-${C.start}${r}+(${C.end}${r}<${C.start}${r}))*24`;
      set(
        'allowance',
        {
          formula: `IF(${span}>=${abs(INFO.minHours)}-0.001,${abs(INFO.allowance)},0)`,
          result: qualifiesForAllowance(d, input.allowanceMinHours) ? input.allowanceCents / 100 : 0,
        },
        EURO,
      );
    } else set('allowance', null, EURO);
    const rowFill = holiday ? HOLIDAY : isVacation ? VACATION : wd === 0 || wd === 6 ? WEEKEND : null;
    if (rowFill) COLS.forEach((_, ci) => (row.getCell(ci + 1).fill = fill(rowFill)));
  });

  // Gesamtzeile und Zusammenfassung
  const first = FIRST_DAY_ROW;
  const last = FIRST_DAY_ROW + dates.length - 1;
  const rng = (key: ColKey) => `${C[key]}${first}:${C[key]}${last}`;
  const totalRow = last + 1;
  const totalHours = round2(workDays.reduce((s, d) => s + round2(d.workMinutes / 60), 0));
  const totalAllowance = workDays.filter((d) => qualifiesForAllowance(d, input.allowanceMinHours)).length * (input.allowanceCents / 100);
  const totalLiters = round2(workDays.reduce((s, d) => s + (d.fueled ? d.fuelLiters : 0), 0));
  const tr = ws.getRow(totalRow);
  const tset = (key: ColKey, value: ExcelJSType.CellValue, fmt?: string) => {
    const c = tr.getCell(C[key]);
    c.value = value;
    if (fmt) c.numFmt = fmt;
    return c;
  };
  tset('weekday', 'Gesamt');
  tset('fueled', { formula: `COUNTIF(${rng('fueled')},"ja")&"x getankt"`, result: `${workDays.filter((d) => d.fueled).length}x getankt` });
  tset('liters', { formula: `SUM(${rng('liters')})`, result: totalLiters }, '0.00');
  tset('hours', { formula: `SUM(${rng('hours')})`, result: totalHours }, '0.00');
  tset('allowance', { formula: `SUM(${rng('allowance')})`, result: totalAllowance }, EURO);
  COLS.forEach((_, ci) => {
    const c = tr.getCell(ci + 1);
    c.font = { bold: true };
    c.fill = fill(LIGHT);
    c.border = border;
    c.alignment = { horizontal: ci === 0 ? 'left' : 'center' };
  });

  const vacInMonth = dates.filter((dt) => !byDate.has(dt) && !holidayName(dt, input.state) && vacSet.has(dt)).length;
  const summary: [string, ExcelJSType.CellValue, string?][] = [
    ['Gesamt Arbeitszeit (h)', { formula: `${C.hours}${totalRow}`, result: totalHours }, '0.00'],
    ['Arbeitstage', { formula: `COUNTIF(${rng('hours')},">0")`, result: workDays.filter((d) => d.workMinutes > 0).length }],
    ['Urlaubstage', { formula: `COUNTIF(${rng('cities')},"Urlaub")`, result: vacInMonth }],
    ['Lohn (brutto)', { formula: `${C.hours}${totalRow}*${INFO.wage}`, result: round2(totalHours * (input.hourlyWageCents / 100)) }, EURO],
  ];
  summary.forEach(([label, value, fmt], i) => {
    const r = totalRow + 2 + i;
    const l = ws.getCell(`A${r}`);
    l.value = label;
    l.font = { bold: true, color: { argb: 'FFFFFFFF' } };
    l.fill = fill(BLUE);
    ws.mergeCells(`A${r}:B${r}`);
    const v = ws.getCell(`C${r}`);
    v.value = value;
    if (fmt) v.numFmt = fmt;
    v.font = { bold: true };
    v.fill = fill(LIGHT);
    v.alignment = { horizontal: 'center' };
    ws.mergeCells(`C${r}:D${r}`);
  });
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
