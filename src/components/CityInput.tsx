import { useLiveQuery } from 'dexie-react-hooks';
import { citySuggestions } from '../lib/repo';

/** Freitext für eine oder mehrere Städte (mit Komma getrennt), mit Vorschlägen aus früheren Einträgen. */
export function CityInput({ value, onChange }: { value: string; onChange: (v: string) => void }) {
  const options = useLiveQuery(citySuggestions, [], []);
  const parts = value.split(',');
  const prefix = parts.slice(0, -1).map((p) => p.trim()).filter(Boolean);
  return (
    <>
      <input list="cities" value={value} onChange={(e) => onChange(e.target.value)} placeholder="z.B. Trier, Luxemburg" autoComplete="off" />
      <datalist id="cities">
        {options
          .filter((c) => !prefix.includes(c))
          .map((c) => (
            <option key={c} value={[...prefix, c].join(', ')} />
          ))}
      </datalist>
    </>
  );
}
