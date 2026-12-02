import { jsPDF } from 'jspdf';
import { writeFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import { buildPdf, monthLabel, weeksWithEntries } from './pdf';
import type { WorkEntry } from './types';

const base = { userId: 'local', createdAt: '', updatedAt: '', deleted: false, note: '', fueled: false, fuelLiters: null, breakMinutes: 30 };
const w = (date: string, start: string, end: string, cities: string): WorkEntry => ({ ...base, id: date + start, date, start, end, cities });

it('Wochen So–Sa mit Einträgen', () => {
  const weeks = weeksWithEntries('2026-12-01', '2026-12-31', ['2026-12-01', '2026-12-15']);
  expect(weeks.map((x) => x[0])).toEqual(['2026-11-29', '2026-12-13']);
  expect(weeks[0][6]).toBe('2026-12-05');
});

it('Monatsname', () => {
  expect(monthLabel('2026-12-01', '2026-12-31')).toBe('Dezember 2026');
});

it('erzeugt ein PDF mit einer Seite pro Woche', async () => {
  const work = [
    w('2026-12-01', '06:30', '16:00', 'Trier, Luxemburg'),
    w('2026-12-02', '07:00', '14:00', 'Trier'),
    w('2026-12-03', '05:45', '18:15', 'Firma – Saarbrücken – Kaiserslautern – Mannheim – zurück über Pirmasens'),
    w('2026-12-08', '07:00', '17:00', 'Köln'),
  ];
  const buf = await buildPdf({ lastName: 'Mustermann', from: '2026-12-01', to: '2026-12-31', work, allowanceCents: 1200, allowanceMinHours: 8 }, jsPDF);
  writeFileSync('/tmp/spesen-test.pdf', Buffer.from(buf));
  const text = Buffer.from(buf).toString('latin1');
  expect(text.match(/\/Type \/Page\b/g)?.length).toBe(2);
});
