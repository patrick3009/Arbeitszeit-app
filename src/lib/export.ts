import type ExcelJSType from 'exceljs';
import { formatDateDE, qualifiesForAllowance, summarizeDays, weekdayDE } from './calc';
import type { WorkEntry } from './types';

export interface ExportInput {
  userName: string;
  from: string;
  to: string;
  work: WorkEntry[];
  allowanceCents: number;
  allowanceMinHours: number;
}

const HEADER_FILL: ExcelJSType.Fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1F4E79' } };
const EURO = '#,##0.00 "€"';

function excelDate(iso: string): Date {
  const [y, m, d] = iso.split('-').map(Number);
  return new Date(Date.UTC(y, m - 1, d));
}

const round2 = (n: number) => Math.round(n * 100) / 100;

export async function buildWorkbook(input: ExportInput, ExcelJS?: typeof ExcelJSType): Promise<ArrayBuffer> {
  const X = ExcelJS ?? (await import('exceljs')).default;
  const wb = new X.Workbook();
  wb.creator = input.userName || 'Arbeitszeit-App';
  wb.created = new Date();
  wb.calcProperties.fullCalcOnLoad = true;
  const days = summarizeDays(input.work);
  const rate = input.allowanceCents / 100;

  // --- Übersicht (enthält den Spesensatz, auf den die Tabelle verweist) ---
  const ov = wb.addWorksheet('Übersicht');
  ov.columns = [{ width: 30 }, { width: 22 }];
  ov.addRow(['Arbeitszeit und Spesen']).font = { bold: true, size: 14 };
  ov.addRow(['Name', input.userName]);
  ov.addRow(['Zeitraum', `${formatDateDE(input.from)} – ${formatDateDE(input.to)}`]);
  ov.addRow([]);
  const rateRow = ov.addRow(['Spesen pro Tag', rate]); // B5
  rateRow.getCell(2).numFmt = EURO;
  rateRow.getCell(2).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFF2CC' } };
  rateRow.getCell(2).note = 'Hier ändern, die Spesen in der Tabelle rechnen sich neu.';
  const minRow = ov.addRow(['Spesen ab Stunden (Beginn bis Ende)', input.allowanceMinHours]); // B6
  minRow.getCell(2).fill = rateRow.getCell(2).fill;
  ov.addRow([]);

  // --- Tabelle: eine Zeile pro Tag ---
  const ws = wb.addWorksheet('Arbeitszeit', {
    views: [{ state: 'frozen', ySplit: 1 }],
    pageSetup: { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0, paperSize: 9 },
  });
  ws.columns = [
    { header: 'Datum', key: 'date', width: 12, style: { numFmt: 'dd.mm.yyyy' } }, // A
    { header: 'Tag', key: 'wd', width: 5 }, // B
    { header: 'Arbeitsbeginn', key: 'start', width: 13 }, // C
    { header: 'Arbeitsende', key: 'end', width: 12 }, // D
    { header: 'Pause (Min.)', key: 'brk', width: 12 }, // E
    { header: 'Arbeitszeit (h)', key: 'hrs', width: 14, style: { numFmt: '0.00' } }, // F
    { header: 'Beginn bis Ende (h)', key: 'span', width: 17, style: { numFmt: '0.00' } }, // G
    { header: 'Städte', key: 'cities', width: 30 }, // H
    { header: 'Getankt', key: 'fueled', width: 9 }, // I
    { header: 'Liter', key: 'liters', width: 9, style: { numFmt: '0.00' } }, // J
    { header: 'Spesen', key: 'allow', width: 11, style: { numFmt: EURO } }, // K
    { header: 'Notiz', key: 'note', width: 30 }, // L
  ];
  const head = ws.getRow(1);
  head.font = { bold: true, color: { argb: 'FFFFFFFF' } };
  head.fill = HEADER_FILL;
  head.height = 20;

  days.forEach((d, i) => {
    const r = i + 2;
    const row = ws.addRow({
      date: excelDate(d.date),
      wd: weekdayDE(d.date),
      start: d.start,
      end: d.end,
      brk: d.breakMinutes,
      hrs: round2(d.workMinutes / 60),
      span: round2(d.spanMinutes / 60),
      cities: d.cities,
      fueled: d.fueled ? 'ja' : 'nein',
      liters: d.fueled ? d.fuelLiters : null,
      note: d.notes,
    });
    row.getCell('allow').value = {
      formula: `IF(G${r}>='Übersicht'!$B$6,'Übersicht'!$B$5,0)`,
      result: qualifiesForAllowance(d, input.allowanceMinHours) ? rate : 0,
    };
  });

  const last = days.length + 1;
  const sum = ws.addRow({ wd: 'Summe' });
  sum.font = { bold: true };
  sum.getCell('date').numFmt = '@';
  const totalHrs = round2(days.reduce((s, d) => s + round2(d.workMinutes / 60), 0));
  const totalLiters = round2(days.reduce((s, d) => s + (d.fueled ? d.fuelLiters : 0), 0));
  const allowDays = days.filter((d) => qualifiesForAllowance(d, input.allowanceMinHours)).length;
  const any = days.length > 0;
  sum.getCell('hrs').value = { formula: any ? `SUM(F2:F${last})` : '0', result: totalHrs };
  sum.getCell('liters').value = { formula: any ? `SUM(J2:J${last})` : '0', result: totalLiters };
  sum.getCell('allow').value = { formula: any ? `SUM(K2:K${last})` : '0', result: allowDays * rate };
  if (any) ws.autoFilter = { from: 'A1', to: `L${last}` };

  // --- Summen in der Übersicht ---
  const s = last + 1;
  const add = (label: string, formula: string, result: number, numFmt?: string) => {
    const r = ov.addRow([label, { formula, result }]);
    if (numFmt) r.getCell(2).numFmt = numFmt;
    return r;
  };
  add('Arbeitstage', `COUNT(Arbeitszeit!A2:A${last})`, days.length);
  add('Arbeitsstunden gesamt', `Arbeitszeit!F${s}`, totalHrs, '0.00 "h"').font = { bold: true };
  add('Tage mit Spesen', `COUNTIF(Arbeitszeit!K2:K${last},">0")`, allowDays);
  add('Spesen gesamt', `Arbeitszeit!K${s}`, allowDays * rate, EURO).font = { bold: true };
  add('Getankt (Liter gesamt)', `Arbeitszeit!J${s}`, totalLiters, '0.00 "l"');

  return (await wb.xlsx.writeBuffer()) as ArrayBuffer;
}

export function exportFileName(userName: string, from: string, to: string, ext = 'xlsx'): string {
  const name = userName.trim().replace(/[^\p{L}\p{N}_-]+/gu, '_');
  return `Arbeitszeit_Spesen_${name ? name + '_' : ''}${from}_bis_${to}.${ext}`;
}
