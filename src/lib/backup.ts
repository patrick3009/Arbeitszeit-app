import { db } from './db';
import type { Settings, VacationDay, WorkEntry } from './types';

interface BackupFile {
  app: 'arbeitszeit';
  version: 1;
  exportedAt: string;
  settings: Settings | undefined;
  work: WorkEntry[];
  vacation?: VacationDay[];
}

export async function createBackup(): Promise<Blob> {
  const [settings, work, vacation] = await Promise.all([db.settings.get('settings'), db.work.toArray(), db.vacation.toArray()]);
  const file: BackupFile = { app: 'arbeitszeit', version: 1, exportedAt: new Date().toISOString(), settings, work, vacation };
  return new Blob([JSON.stringify(file)], { type: 'application/json' });
}

/** Spielt eine Sicherung ein. Einträge mit gleicher ID werden überschrieben, andere bleiben. */
export async function restoreBackup(file: File): Promise<{ work: number }> {
  const data = JSON.parse(await file.text()) as BackupFile;
  if (data.app !== 'arbeitszeit' || !Array.isArray(data.work)) throw new Error('Das ist keine Sicherung dieser App.');
  await db.transaction('rw', [db.work, db.settings, db.vacation], async () => {
    if (data.settings) await db.settings.put(data.settings);
    await db.work.bulkPut(data.work);
    if (data.vacation) await db.vacation.bulkPut(data.vacation);
  });
  return { work: data.work.length };
}
