// Alle Datensätze tragen userId, updatedAt und deleted, damit später ein
// Server-Sync für mehrere Nutzer ergänzt werden kann, ohne das Schema zu ändern.
import type { StateCode } from './holidays';

export interface BaseRecord {
  id: string;
  userId: string;
  createdAt: string; // ISO
  updatedAt: string; // ISO
  deleted: boolean;
}

export interface WorkEntry extends BaseRecord {
  date: string; // YYYY-MM-DD
  start: string; // HH:MM
  end: string | null; // HH:MM, null solange die Stempeluhr läuft
  breakMinutes: number;
  cities: string; // besuchte Städte, für die Spesen
  fueled: boolean;
  fuelLiters: number | null;
  note: string;
}

/** Ein Urlaubstag. Ein Zeitraum wird als einzelne Tage gespeichert (nur Montag bis Freitag). */
export interface VacationDay extends BaseRecord {
  date: string; // YYYY-MM-DD
}

export interface Settings {
  id: 'settings';
  userId: string;
  userName: string;
  lastName: string; // Nachname für die PDF-Spesenabrechnung
  hourlyWageCents: number; // Stundenlohn brutto, für den Lohn im Excel-Export
  allowanceCents: number; // Spesen pro Tag
  allowanceMinHours: number; // ab so vielen Stunden (Beginn bis Ende) gibt es Spesen
  vacationDaysPerYear: number; // Urlaubsanspruch pro Jahr
  state: StateCode | ''; // Bundesland für die Feiertage
}

export const DEFAULT_SETTINGS: Omit<Settings, 'userId'> = {
  id: 'settings',
  userName: '',
  lastName: '',
  hourlyWageCents: 0,
  allowanceCents: 1200,
  allowanceMinHours: 8,
  vacationDaysPerYear: 0,
  state: '',
};
