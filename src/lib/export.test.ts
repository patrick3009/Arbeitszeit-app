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
const input = {
  userName: 'Patrick Muster', work, allowanceCents: 1200, allowanceMinHours: 8, hourlyWageCents: 1800,
  vacationDaysPerYear: 30, state: 'RP' as const,
  // 25.12. ist Feiertag und zählt nicht als Urlaub
  vacationDates: ['2026-06-01', '2026-12-07', '2026-12-08', '2026-12-25', '2027-01-05'],
};

it('ein Blatt pro Monat, Name und Monat oben, jeder Tag eine Zeile, Leerzeile nach jeder Woche', async () => {
  const buf = await buildWorkbook({ ...input, from: '2026-12-01', to: '2027-01-31' }, ExcelJS);
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buf);
  expect(wb.worksheets.map((w) => w.name)).toEqual(['Dezember 2026', 'Januar 2027']);
  const ws = wb.getWorksheet('Dezember 2026')!;

  // Zeile 1: nur Name und Monat
  expect(ws.getCell('A1').value).toBe('Name');
  expect(ws.getCell('B1').value).toBe('Patrick Muster');
  expect(ws.getCell('E1').value).toBe('Monat');
  expect(ws.getCell('F1').value).toBe('Dezember 2026');
  expect(ws.getCell('I1').value).toBeNull();
  expect(ws.getRow(3).values).toEqual([, 'Tag', 'Datum', 'Beginn', 'Ende', 'Städte', 'Liter getankt', 'Arbeitszeit', 'Spesen']);

  // Zeile 4 = Di 1.12.: Arbeit mit Spesen, Einheiten l und h, Tag linksbündig, Städte zentriert
  expect(ws.getCell('A4').value).toBe('Dienstag');
  expect(ws.getCell('A4').alignment?.horizontal).toBe('left');
  expect(ws.getCell('E4').value).toBe('Trier');
  expect(ws.getCell('E4').alignment?.horizontal).toBe('center');
  expect(ws.getCell('F4').value).toBe(52.4);
  expect(ws.getCell('F4').numFmt).toBe('0.00 "l"');
  expect(ws.getCell('G4').value).toBe(8);
  expect(ws.getCell('G4').numFmt).toBe('0.00 "h"');
  expect(ws.getCell('H4').value).toMatchObject({ formula: 'IF((D4-C4+(D4<C4))*24>=8-0.001,12,0)', result: 12 });
  expect(ws.getCell('G5').value).toBe(6.5);
  expect(ws.getCell('F5').value).toBeNull();

  // So 6.12. in Zeile 9, Leerzeile 10, Mo 7.12. (Urlaub) in Zeile 11
  expect(ws.getCell('A9').value).toBe('Sonntag');
  expect(ws.getCell('A10').value).toBeNull();
  expect(ws.getCell('A11').value).toBe('Montag');
  expect(ws.getCell('E11').value).toBe('Urlaub');
  // 25./26.12. in Zeilen 31/32: Feiertag
  expect(ws.getCell('E31').value).toBe('Feiertag');
  expect(ws.getCell('E32').value).toBe('Feiertag');
  // Do 31.12. in Zeile 38, 3 Leerzeilen, Gesamt in 42
  expect(ws.getCell('A38').value).toBe('Donnerstag');
  expect([39, 40, 41].map((r) => ws.getCell(`A${r}`).value)).toEqual([null, null, null]);
  expect(ws.getCell('A42').value).toBe('Gesamt');
  expect(ws.getCell('F42').value).toMatchObject({ formula: 'SUM(F4:F38)', result: 52.4 });
  expect(ws.getCell('G42').value).toMatchObject({ formula: 'SUM(G4:G38)', result: 14.5 });
  expect(ws.getCell('H42').value).toMatchObject({ formula: 'SUM(H4:H38)', result: 12 });

  // Zusammenfassung ab Zeile 44, Werte rechtsbündig
  const summary = [44, 45, 46, 47, 48, 49].map((r) => ws.getCell(`A${r}`).value);
  expect(summary).toEqual(['Gesamt Arbeitszeit', 'Arbeitstage', 'Urlaubstage genommen', 'Resturlaub', 'Stundenlohn', 'Lohn (brutto)']);
  expect(ws.getCell('C44').value).toMatchObject({ formula: 'G42', result: 14.5 });
  expect(ws.getCell('C44').alignment?.horizontal).toBe('right');
  expect(ws.getCell('C45').value).toMatchObject({ formula: 'COUNTIF(G4:G38,">0")', result: 2 });
  expect(ws.getCell('C46').value).toBe(3); // Juni + 7./8.12., nicht der Feiertag
  expect(ws.getCell('C47').value).toMatchObject({ formula: '30-C46', result: 27 });
  expect(ws.getCell('C48').value).toBe(18);
  expect(ws.getCell('C49').value).toMatchObject({ formula: 'G42*C48', result: 261 });

  // Januar: neues Jahr, Neujahr ist Feiertag, So 3.1. dann Leerzeile
  const jan = wb.getWorksheet('Januar 2027')!;
  expect(jan.getCell('A4').value).toBe('Freitag');
  expect(jan.getCell('E4').value).toBe('Feiertag');
  expect(jan.getCell('A7').value).toBeNull();
  expect(jan.getCell('A8').value).toBe('Montag');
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
