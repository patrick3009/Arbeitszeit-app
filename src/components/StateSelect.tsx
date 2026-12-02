import { useLiveQuery } from 'dexie-react-hooks';
import { STATES, type StateCode } from '../lib/holidays';
import { getSettings, saveSettings } from '../lib/repo';

/** Auswahl des Bundeslands für die Feiertage. Wird sofort gespeichert. */
export function StateSelect({ label = 'Bundesland (für die Feiertage)' }: { label?: string }) {
  const settings = useLiveQuery(getSettings, []);
  if (!settings) return null;
  return (
    <label className="field">
      <span>{label}</span>
      <select value={settings.state} onChange={(e) => saveSettings({ state: e.target.value as StateCode | '' })}>
        <option value="">Bitte wählen</option>
        {Object.entries(STATES).map(([code, name]) => (
          <option key={code} value={code}>{name}</option>
        ))}
      </select>
    </label>
  );
}
