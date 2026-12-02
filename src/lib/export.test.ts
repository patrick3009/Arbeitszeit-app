import ExcelJS from 'exceljs';
import { expect, it } from 'vitest';
import { buildWorkbook, exportFileName } from './export';
import type { WorkEntry } from './types';

const base = { userId: 'local', createdAt: '', updatedAt: '', deleted: false, note: '' };
const work: WorkEntry[] = [
  { ...base, id: 'w1', date: '2026-12-01', start: '06:30', end: '15:00', breakMinutes: 30, cities: 'Trier, Luxemburg', fueled: true, fuelLiters: 52.4 },
  { ...base, id: 'w2', date: '2026-12-02', start: '07:00', end: '12:00', breakMinutes: 0, cities: 'Trier', fueled: false, fuelLiters: null },
  { ...base, id: 'w3', date: '2026-12-02', start: '12:30', end: '14:00', breakMinutes: 0, cities: 'Trier', fueled: false, fuelLiters: null },
  { ...base, id: 'w4', date: '2026-12-03', start: '08:00', end: null, breakMinutes: 0, cities: '', fueled: false, fuelLiters: null },
];

it('baut die Tabelle mit einer Zeile pro Tag und Spesen ab 8 h', async () => {
  const buf = await buildWorkbook(
    { userName: 'Patrick', from: '2026-12-01', to: '2026-12-31', work, allowanceCents: 1400, allowanceMinHours: 8 },
    ExcelJS,
  );
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buf);
  expect(wb.worksheets.map((w) => w.name)).toEqual(['Übersicht', 'Arbeitszeit']);
  const ws = wb.getWorksheet('Arbeitszeit')!;
  expect(ws.rowCount).toBe(4); // Kopf, 2 Tage, Summe

  // Tag 1: 8,5 h Beginn bis Ende -> Spesen
  expect(ws.getCell('C2').value).toBe('06:30');
  expect(ws.getCell('F2').value).toBe(8);
  expect(ws.getCell('G2').value).toBe(8.5);
  expect(ws.getCell('H2').value).toBe('Trier, Luxemburg');
  expect(ws.getCell('I2').value).toBe('ja');
  expect(ws.getCell('J2').value).toBe(52.4);
  expect(ws.getCell('K2').value).toMatchObject({ formula: "IF(G2>='Übersicht'!$B$6,'Übersicht'!$B$5,0)", result: 14 });

  // Tag 2: zwei Einträge, 07:00 bis 14:00 = 7 h -> keine Spesen
  expect(ws.getCell('C3').value).toBe('07:00');
  expect(ws.getCell('D3').value).toBe('14:00');
  expect(ws.getCell('F3').value).toBe(6.5);
  expect(ws.getCell('H3').value).toBe('Trier');
  expect(ws.getCell('K3').value).toMatchObject({ formula: "IF(G3>='Übersicht'!$B$6,'Übersicht'!$B$5,0)" });

  expect(ws.getCell('K4').value).toMatchObject({ formula: 'SUM(K2:K3)', result: 14 });
  const ov = wb.getWorksheet('Übersicht')!;
  expect(ov.getCell('B5').value).toBe(14);
  expect(ov.getCell('B11').value).toMatchObject({ formula: 'Arbeitszeit!K4', result: 14 });
});

it('Dateiname', () => {
  expect(exportFileName('Max Muster', '2026-12-01', '2026-12-31')).toBe('Arbeitszeit_Spesen_Max_Muster_2026-12-01_bis_2026-12-31.xlsx');
});
