// Einzige Stelle, die direkt auf die Datenbank zugreift. Für den späteren
// Mehrbenutzer-Betrieb wird hier der Abgleich mit dem Server ergänzt.
import { db } from './db';
import { listDates, isWeekend } from './calc';
import { holidayName, type StateCode } from './holidays';
import { DEFAULT_SETTINGS, type Settings, type VacationDay, type WorkEntry } from './types';

const LOCAL_USER = 'local';

function now() {
  return new Date().toISOString();
}

export async function getSettings(): Promise<Settings> {
  const s = await db.settings.get('settings');
  return { ...DEFAULT_SETTINGS, userId: LOCAL_USER, ...s };
}

export async function saveSettings(patch: Partial<Omit<Settings, 'id'>>) {
  await db.settings.put({ ...(await getSettings()), ...patch, id: 'settings' });
}

export type NewWork = Omit<WorkEntry, 'id' | 'userId' | 'createdAt' | 'updatedAt' | 'deleted'>;

export async function addWork(data: NewWork): Promise<string> {
  const t = now();
  const id = crypto.randomUUID();
  await db.work.add({ ...data, id, userId: LOCAL_USER, createdAt: t, updatedAt: t, deleted: false });
  return id;
}

export async function updateWork(id: string, data: Partial<NewWork>) {
  await db.work.update(id, { ...data, updatedAt: now() });
}

export async function deleteWork(id: string) {
  await db.work.update(id, { deleted: true, updatedAt: now() });
}

export async function getWork(id: string): Promise<WorkEntry | undefined> {
  return db.work.get(id);
}

export async function listWork(from: string, to: string): Promise<WorkEntry[]> {
  const rows = await db.work.where('date').between(from, to, true, true).toArray();
  return rows.filter((r) => !r.deleted).sort((a, b) => (a.date + a.start).localeCompare(b.date + b.start));
}

export async function getRunningWork(): Promise<WorkEntry | undefined> {
  const rows = await db.work.filter((r) => !r.deleted && r.end === null).toArray();
  return rows[0];
}

export async function citySuggestions(): Promise<string[]> {
  const rows = await db.work.toArray();
  const set = new Set<string>();
  for (const r of rows) if (!r.deleted) for (const c of r.cities.split(/\s*[,;]\s*/)) if (c.trim()) set.add(c.trim());
  return [...set].sort((a, b) => a.localeCompare(b, 'de'));
}

/** Trägt Urlaub von bis ein. Wochenenden, Feiertage und schon eingetragene Tage werden übersprungen. Gibt die Anzahl neuer Tage zurück. */
export async function addVacationRange(from: string, to: string, state: StateCode | ''): Promise<number> {
  const existing = new Set((await listVacation(from, to)).map((v) => v.date));
  const t = now();
  const days: VacationDay[] = listDates(from, to)
    .filter((d) => !isWeekend(d) && !holidayName(d, state) && !existing.has(d))
    .map((date) => ({ id: crypto.randomUUID(), userId: LOCAL_USER, createdAt: t, updatedAt: t, deleted: false, date }));
  await db.vacation.bulkAdd(days);
  return days.length;
}

export async function deleteVacation(id: string) {
  await db.vacation.update(id, { deleted: true, updatedAt: now() });
}

export async function listVacation(from: string, to: string): Promise<VacationDay[]> {
  const rows = await db.vacation.where('date').between(from, to, true, true).toArray();
  return rows.filter((r) => !r.deleted).sort((a, b) => a.date.localeCompare(b.date));
}

/** Löscht alle Arbeits- und Urlaubstage endgültig, auf Wunsch auch die Einstellungen. */
export async function deleteAllData(alsoSettings: boolean) {
  await db.transaction('rw', [db.work, db.vacation, db.settings], async () => {
    await db.work.clear();
    await db.vacation.clear();
    if (alsoSettings) await db.settings.clear();
  });
}
