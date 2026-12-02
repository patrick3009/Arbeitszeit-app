import ExcelJS from 'exceljs';
import { expect, it } from 'vitest';
import { buildWorkbook, exportFileName, monthsInRange } from './export';
import type { WorkEntry } from './types';

const base = { userId: 'local', createdAt: '', updatedAt: '', deleted: false, note: '' };
const work: WorkEntry[] = [
  { ...base, id: 'w1', date: '2026-12-01', start: '06:30', end: '15:00', breakMinutes: 30, cities: 'Trier', fueled: true, fuelLiters: 52.4 },
  { ...base, id: 'w2', date: '2026-12-02', start: '07:00', end: '12:00', breakMinutes: 0, cities: 'Trier', fueled: false, fuelLiters: null },
  { ...base, id: 'w3', date: '2026-12-02', start: '12:30', end: '14:00', breakMinutes: 0, cities: 'Trier', fueled: false, fuelLiters: null },
  { ...base, id: 'w4', date: '2026-12-03', start: '08:00', end: null, breakMinutes: 0, cities: '', fueled: false, fuelLiters: null },
  { ...base, id: 'w5', date: '2027-01-04', start: '08:00', end: '16:00', breakMinutes: 0, cities: '', fueled: false, fuelLiters: null },
];
const input = { userName: 'Patrick Muster', work, allowanceCents: 1200, allowanceMinHours: 8, hourlyWageCents: 1800 };

it('ein Blatt pro Monat, Tage als Spalten, Gesamtspalte mit Lohn', async () => {
  const buf = await buildWorkbook({ ...input, from: '2026-12-01', to: '2027-01-31' }, ExcelJS);
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buf);
  expect(wb.worksheets.map((w) => w.name)).toEqual(['Dezember 2026', 'Januar 2027']);
  const ws = wb.getWorksheet('Dezember 2026')!;

  // Spalte A: Infos, Spalte B leer, Spalte C Beschriftungen
  expect(ws.getCell('A2').value).toBe('Patrick Muster');
  expect(ws.getCell('A5').value).toBe('Dezember 2026');
  expect(ws.getCell('A8').value).toBe(18);
  expect(ws.getCell('B1').value).toBeNull();
  expect(ws.getCell('C3').value).toBe('Beginn');

  // Tag 1 in Spalte D: 8,5 h Beginn bis Ende -> Spesen
  expect(ws.getCell('D1').value).toBe('Dienstag');
  expect((ws.getCell('D3').value as Date).toISOString()).toBe('1899-12-30T06:30:00.000Z');
  expect(ws.getCell('D5').value).toBe('ja');
  expect(ws.getCell('D6').value).toBe(52.4);
  expect(ws.getCell('D7').value).toBe(8);
  expect(ws.getCell('D8').value).toMatchObject({ formula: 'IF((D4-D3+(D4<D3))*24>=$A$14-0.001,$A$11,0)', result: 12 });

  // Tag 2 in Spalte E: zwei Einträge zusammengefasst, 7 h -> keine Spesen
  expect((ws.getCell('E4').value as Date).toISOString()).toBe('1899-12-30T14:00:00.000Z');
  expect(ws.getCell('E7').value).toBe(6.5);

  // Gesamtspalte F
  expect(ws.getCell('F1').value).toBe('Gesamt');
  expect(ws.getCell('F7').value).toMatchObject({ formula: 'SUM(D7:E7)', result: 14.5 });
  expect(ws.getCell('F8').value).toMatchObject({ formula: 'SUM(D8:E8)', result: 12 });
  expect(ws.getCell('C10').value).toBe('Arbeitstage');
  expect(ws.getCell('F10').value).toMatchObject({ formula: 'COUNT(D2:E2)', result: 2 });
  expect(ws.getCell('C11').value).toBe('Lohn (brutto)');
  expect(ws.getCell('F11').value).toMatchObject({ formula: 'F7*A8', result: 261 });

  const jan = wb.getWorksheet('Januar 2027')!;
  expect(jan.getCell('D1').value).toBe('Montag');
  expect(jan.getCell('E1').value).toBe('Gesamt');
});

it('Monate im Zeitraum', () => {
  expect(monthsInRange('2026-11-15', '2027-01-10').map((m) => [m.label, m.from, m.to])).toEqual([
    ['November 2026', '2026-11-15', '2026-11-30'],
    ['Dezember 2026', '2026-12-01', '2026-12-31'],
    ['Januar 2027', '2027-01-01', '2027-01-10'],
  ]);
});

it('Dateiname', () => {
  expect(exportFileName('Max Muster', '2026-12-01', '2026-12-31')).toBe('Arbeitszeit_Spesen_Max_Muster_2026-12-01_bis_2026-12-31.xlsx');
});
