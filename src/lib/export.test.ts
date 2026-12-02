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

it('ein Blatt pro Monat, Infos in Zeile 1, jeder Tag eine Zeile', async () => {
  const buf = await buildWorkbook({ ...input, from: '2026-12-01', to: '2027-01-31' }, ExcelJS);
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buf);
  expect(wb.worksheets.map((w) => w.name)).toEqual(['Dezember 2026', 'Januar 2027']);
  const ws = wb.getWorksheet('Dezember 2026')!;

  // Zeile 1: Informationen, Zeile 2 leer, Zeile 3 Spaltenköpfe
  expect(ws.getCell('A1').value).toBe('Name');
  expect(ws.getCell('B1').value).toBe('Patrick Muster');
  expect(ws.getCell('D1').value).toBe('Dezember 2026');
  expect(ws.getCell('G1').value).toBe(18);
  expect(ws.getCell('M1').value).toBe(30);
  expect(ws.getCell('O1').value).toBe(3); // Juni + 7./8.12., nicht der Feiertag
  expect(ws.getCell('Q1').value).toMatchObject({ formula: 'M1-O1', result: 27 });
  expect(ws.getCell('A2').value).toBeNull();
  expect(ws.getRow(3).values).toEqual([, 'Tag', 'Datum', 'Beginn', 'Ende', 'Städte', 'Getankt', 'Liter', 'Arbeitszeit (h)', 'Spesen']);

  // Zeile 4 = 1.12.: Arbeit mit Spesen
  expect(ws.getCell('A4').value).toBe('Dienstag');
  expect((ws.getCell('C4').value as Date).toISOString()).toBe('1899-12-30T06:30:00.000Z');
  expect(ws.getCell('E4').value).toBe('Trier');
  expect(ws.getCell('F4').value).toBe('ja');
  expect(ws.getCell('G4').value).toBe(52.4);
  expect(ws.getCell('H4').value).toBe(8);
  expect(ws.getCell('I4').value).toMatchObject({ formula: 'IF((D4-C4+(D4<C4))*24>=$K$1-0.001,$I$1,0)', result: 12 });
  // 2.12.: zwei Einträge, 7 h, keine Spesen
  expect(ws.getCell('H5').value).toBe(6.5);
  // 3.12.: nur laufender Eintrag -> leer
  expect(ws.getCell('H6').value).toBeNull();
  // 7.12. (Zeile 10): Urlaub, 25./26.12. (Zeilen 28/29): Feiertag
  expect(ws.getCell('A10').value).toBe('Montag');
  expect(ws.getCell('E10').value).toBe('Urlaub');
  expect(ws.getCell('E28').value).toBe('Feiertag');
  expect(ws.getCell('E29').value).toBe('Feiertag');
  // 31 Tage -> Zeilen 4..34, Gesamt in 35
  expect(ws.getCell('A34').value).toBe('Donnerstag');
  expect(ws.getCell('A35').value).toBe('Gesamt');
  expect(ws.getCell('H35').value).toMatchObject({ formula: 'SUM(H4:H34)', result: 14.5 });
  expect(ws.getCell('I35').value).toMatchObject({ formula: 'SUM(I4:I34)', result: 12 });

  // Zusammenfassung ab Zeile 37
  expect(ws.getCell('A37').value).toBe('Gesamt Arbeitszeit (h)');
  expect(ws.getCell('C37').value).toMatchObject({ formula: 'H35', result: 14.5 });
  expect(ws.getCell('C38').value).toMatchObject({ formula: 'COUNTIF(H4:H34,">0")', result: 2 });
  expect(ws.getCell('C39').value).toMatchObject({ formula: 'COUNTIF(E4:E34,"Urlaub")', result: 2 });
  expect(ws.getCell('A40').value).toBe('Lohn (brutto)');
  expect(ws.getCell('C40').value).toMatchObject({ formula: 'H35*G1', result: 261 });

  // Januar: neues Jahr, Neujahr ist Feiertag
  const jan = wb.getWorksheet('Januar 2027')!;
  expect(jan.getCell('O1').value).toBe(1);
  expect(jan.getCell('A4').value).toBe('Freitag');
  expect(jan.getCell('E4').value).toBe('Feiertag');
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
