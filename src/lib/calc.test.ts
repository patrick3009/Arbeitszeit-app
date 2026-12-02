import { describe, expect, it } from 'vitest';
import { formatDuration, monthRange, parseEuro, workMinutes } from './calc';

describe('workMinutes', () => {
  it('zieht die Pause ab', () => {
    expect(workMinutes({ start: '08:00', end: '16:30', breakMinutes: 30 })).toBe(480);
  });
  it('rechnet über Mitternacht', () => {
    expect(workMinutes({ start: '22:00', end: '02:00', breakMinutes: 0 })).toBe(240);
  });
  it('laufender Eintrag zählt 0', () => {
    expect(workMinutes({ start: '08:00', end: null, breakMinutes: 0 })).toBe(0);
  });
});

describe('parseEuro', () => {
  it('versteht deutsches Format', () => {
    expect(parseEuro('12,50')).toBe(1250);
    expect(parseEuro('1.234,56 €')).toBe(123456);
    expect(parseEuro('7.5')).toBe(750);
  });
  it('lehnt Unsinn ab', () => {
    expect(parseEuro('abc')).toBeNull();
    expect(parseEuro('')).toBeNull();
    expect(parseEuro('-3')).toBeNull();
  });
});

it('formatDuration', () => {
  expect(formatDuration(485)).toBe('8:05 h');
});

it('monthRange Februar Schaltjahr', () => {
  expect(monthRange(2028, 2)).toEqual({ from: '2028-02-01', to: '2028-02-29' });
});

import { summarizeDays } from './calc';
it('summarizeDays über Mitternacht', () => {
  const b = { userId: '', createdAt: '', updatedAt: '', deleted: false, note: '', cities: '', fueled: false, fuelLiters: null };
  const [d] = summarizeDays([{ ...b, id: '1', date: '2026-12-01', start: '20:00', end: '05:00', breakMinutes: 30 }]);
  expect(d.spanMinutes).toBe(540);
  expect(d.workMinutes).toBe(510);
  expect(d.end).toBe('05:00');
});

import { isWeekend, listDates } from './calc';
it('listDates und Wochenende', () => {
  expect(listDates('2026-12-30', '2027-01-02')).toEqual(['2026-12-30', '2026-12-31', '2027-01-01', '2027-01-02']);
  expect(isWeekend('2026-12-05')).toBe(true);
  expect(isWeekend('2026-12-07')).toBe(false);
});
