import Dexie, { type EntityTable } from 'dexie';
import type { Settings, VacationDay, WorkEntry } from './types';

export const db = new Dexie('arbeitszeit') as Dexie & {
  work: EntityTable<WorkEntry, 'id'>;
  settings: EntityTable<Settings, 'id'>;
  vacation: EntityTable<VacationDay, 'id'>;
};

db.version(1).stores({
  work: 'id, userId, date, updatedAt',
  settings: 'id',
});

db.version(2).stores({
  vacation: 'id, userId, date, updatedAt',
});
