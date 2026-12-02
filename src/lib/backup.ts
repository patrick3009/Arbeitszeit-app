import { db } from './db';
import type { Settings, WorkEntry } from './types';

interface BackupFile {
  app: 'arbeitszeit';
  version: 1;
  exportedAt: string;
  settings: Settings | undefined;
  work: WorkEntry[];
}

export async function createBackup(): Promise<Blob> {
  const [settings, work] = await Promise.all([db.settings.get('settings'), db.work.toArray()]);
  const file: BackupFile = { app: 'arbeitszeit', version: 1, exportedAt: new Date().toISOString(), settings, work };
  return new Blob([JSON.stringify(file)], { type: 'application/json' });
}

/** Spielt eine Sicherung ein. Einträge mit gleicher ID werden überschrieben, andere bleiben. */
export async function restoreBackup(file: File): Promise<{ work: number }> {
  const data = JSON.parse(await file.text()) as BackupFile;
  if (data.app !== 'arbeitszeit' || !Array.isArray(data.work)) throw new Error('Das ist keine Sicherung dieser App.');
  await db.transaction('rw', db.work, db.settings, async () => {
    if (data.settings) await db.settings.put(data.settings);
    await db.work.bulkPut(data.work);
  });
  return { work: data.work.length };
}
