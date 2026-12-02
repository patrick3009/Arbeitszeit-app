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
const LITER = '0.00 "L"';
const HOURS = '0.00 "h"';
const BLUE = 'FF1F4E79';
const LIGHT = 'FFDDEBF7';
const WEEKEND = 'FFEDEDED';
const VACATION = 'FFE2F0D9';
const HOLIDAY = 'FFFCE4D6';

// Zeile 1: Name und Monat, Zeile 2 leer, Zeile 3 Spaltenköpfe, ab Zeile 4 die Tage
const HEADER_ROW = 3;
const FIRST_DAY_ROW = 4;

// Spalten der Tageszeilen
const COLS = [
  { key: 'weekday', header: 'Tag', width: 12 },
  { key: 'date', header: 'Datum', width: 14 },
  { key: 'start', header: 'Beginn', width: 10 },
  { key: 'end', header: 'Ende', width: 10 },
  { key: 'cities', header: 'Städte', width: 30 },
  { key: 'fueled', header: 'Getankt', width: 12 },
  { key: 'liters', header: 'Liter', width: 12 },
  { key: 'hours', header: 'Arbeitszeit', width: 13 },
  { key: 'allowance', header: 'Spesen', width: 13 },
] as const;
type ColKey = (typeof COLS)[number]['key'];
const C = Object.fromEntries(COLS.map((c, i) => [c.key, String.fromCharCode(65 + i)])) as Record<ColKey, string>;

const round2 = (n: number) => Math.round(n * 100) / 100;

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

  // Zeile 1: nur Name und Monat
  const info: [string, string, string, string][] = [
    ['A1', 'Name', 'B1', input.userName],
    ['E1', 'Monat', 'F1', month.label],
  ];
  for (const [labelAddr, label, valueAddr, value] of info) {
    const l = ws.getCell(labelAddr);
    l.value = label;
    l.font = { bold: true, color: { argb: 'FF595959' } };
    l.alignment = { horizontal: 'right', vertical: 'middle' };
    const v = ws.getCell(valueAddr);
    v.value = value;
    v.font = { bold: true, size: 13 };
    v.alignment = { horizontal: 'left', vertical: 'middle' };
  }
  ws.mergeCells('B1:D1');
  ws.mergeCells('F1:I1');
  ws.getRow(1).height = 24;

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

  // Ab Zeile 4: jeder Tag eine Zeile, nach jedem Sonntag eine Leerzeile
  const minHours = input.allowanceMinHours;
  const rate = input.allowanceCents / 100;
  let r = FIRST_DAY_ROW;
  dates.forEach((date, i) => {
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
      c.alignment = { horizontal: 'center', vertical: 'middle' };
      c.border = border;
      return c;
    };
    set('weekday', WEEKDAYS[wd]).font = { bold: true };
    set('date', excelDate(date), 'dd.mm.yyyy');
    set('start', d ? excelTime(d.start) : null, 'hh:mm');
    set('end', d ? excelTime(d.end) : null, 'hh:mm');
    set('cities', d ? d.cities : holiday ? 'Feiertag' : isVacation ? 'Urlaub' : null);
    set('fueled', d ? (d.fueled ? 'ja' : 'nein') : null);
    set('liters', d?.fueled ? d.fuelLiters : null, LITER);
    set('hours', d ? round2(d.workMinutes / 60) : null, HOURS);
    if (d) {
      // Spesen, wenn zwischen Beginn und Ende mindestens die eingestellten Stunden liegen
      const span = `(${C.end}${r}-${C.start}${r}+(${C.end}${r}<${C.start}${r}))*24`;
      set(
        'allowance',
        { formula: `IF(${span}>=${minHours}-0.001,${rate},0)`, result: qualifiesForAllowance(d, minHours) ? rate : 0 },
        EURO,
      );
    } else set('allowance', null, EURO);
    const rowFill = holiday ? HOLIDAY : isVacation ? VACATION : wd === 0 || wd === 6 ? WEEKEND : null;
    if (rowFill) COLS.forEach((_, ci) => (row.getCell(ci + 1).fill = fill(rowFill)));
    r++;
    if (wd === 0 && i < dates.length - 1) r++; // Leerzeile nach jeder Woche (Montag bis Sonntag)
  });

  // Gesamtzeile
  const first = FIRST_DAY_ROW;
  const last = r - 1;
  const rng = (key: ColKey) => `${C[key]}${first}:${C[key]}${last}`;
  const totalRow = r;
  const totalHours = round2(workDays.reduce((s, d) => s + round2(d.workMinutes / 60), 0));
  const totalAllowance = workDays.filter((d) => qualifiesForAllowance(d, minHours)).length * rate;
  const totalLiters = round2(workDays.reduce((s, d) => s + (d.fueled ? d.fuelLiters : 0), 0));
  const tr = ws.getRow(totalRow);
  const tset = (key: ColKey, value: ExcelJSType.CellValue, fmt?: string) => {
    const c = tr.getCell(C[key]);
    c.value = value;
    if (fmt) c.numFmt = fmt;
  };
  tset('weekday', 'Gesamt');
  tset('fueled', { formula: `COUNTIF(${rng('fueled')},"ja")&"x getankt"`, result: `${workDays.filter((d) => d.fueled).length}x getankt` });
  tset('liters', { formula: `SUM(${rng('liters')})`, result: totalLiters }, LITER);
  tset('hours', { formula: `SUM(${rng('hours')})`, result: totalHours }, HOURS);
  tset('allowance', { formula: `SUM(${rng('allowance')})`, result: totalAllowance }, EURO);
  COLS.forEach((_, ci) => {
    const c = tr.getCell(ci + 1);
    c.font = { bold: true };
    c.fill = fill(LIGHT);
    c.border = border;
    c.alignment = { horizontal: ci === 0 ? 'left' : 'center' };
  });

  // Zusammenfassung
  const taken = vacation.filter((d) => d.slice(0, 4) === month.key.slice(0, 4) && d <= month.to).length;
  const s0 = totalRow + 2;
  const takenRow = s0 + 2;
  const wageRow = s0 + 4;
  const summary: [string, ExcelJSType.CellValue, string?][] = [
    ['Gesamt Arbeitszeit', { formula: `${C.hours}${totalRow}`, result: totalHours }, HOURS],
    ['Arbeitstage', { formula: `COUNTIF(${rng('hours')},">0")`, result: workDays.filter((d) => d.workMinutes > 0).length }],
    ['Urlaubstage genommen', taken],
    ['Resturlaub', { formula: `${input.vacationDaysPerYear}-C${takenRow}`, result: input.vacationDaysPerYear - taken }],
    ['Stundenlohn', input.hourlyWageCents / 100, EURO],
    ['Lohn (brutto)', { formula: `${C.hours}${totalRow}*C${wageRow}`, result: round2(totalHours * (input.hourlyWageCents / 100)) }, EURO],
  ];
  summary.forEach(([label, value, fmt], i) => {
    const row = s0 + i;
    const l = ws.getCell(`A${row}`);
    l.value = label;
    l.font = { bold: true, color: { argb: 'FFFFFFFF' } };
    l.fill = fill(BLUE);
    ws.mergeCells(`A${row}:B${row}`);
    const v = ws.getCell(`C${row}`);
    v.value = value;
    if (fmt) v.numFmt = fmt;
    v.font = { bold: true };
    v.fill = fill(LIGHT);
    v.alignment = { horizontal: 'center' };
    ws.mergeCells(`C${row}:D${row}`);
  });
  ws.getCell(`C${takenRow}`).note = `Urlaubstage ${month.key.slice(0, 4)} bis Ende ${month.label}`;
  ws.getCell(`C${takenRow + 1}`).note = `Anspruch: ${input.vacationDaysPerYear} Tage im Jahr`;
  ws.getCell(`C${wageRow}`).note = 'Hier ändern, der Lohn rechnet sich neu.';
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
