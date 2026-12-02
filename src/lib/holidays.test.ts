import { expect, it } from 'vitest';
import { easterSunday, holidayName, holidaysForYear } from './holidays';

it('Ostersonntag', () => {
  expect(easterSunday(2026).toDateString()).toBe(new Date(2026, 3, 5).toDateString());
  expect(easterSunday(2027).toDateString()).toBe(new Date(2027, 2, 28).toDateString());
});

it('Feiertage nach Bundesland', () => {
  expect(holidayName('2026-12-25', '')).toBe('1. Weihnachtstag');
  expect(holidayName('2026-06-04', 'RP')).toBe('Fronleichnam');
  expect(holidayName('2026-06-04', 'NI')).toBeUndefined();
  expect(holidayName('2026-11-18', 'SN')).toBe('Buß- und Bettag');
  expect(holidayName('2026-11-01', 'BY')).toBe('Allerheiligen');
  expect(holidaysForYear(2026, '').size).toBe(9);
});
