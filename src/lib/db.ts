import Dexie, { type EntityTable } from 'dexie';
import type { Settings, WorkEntry } from './types';

export const db = new Dexie('arbeitszeit') as Dexie & {
  work: EntityTable<WorkEntry, 'id'>;
  settings: EntityTable<Settings, 'id'>;
};

db.version(1).stores({
  work: 'id, userId, date, updatedAt',
  settings: 'id',
});
