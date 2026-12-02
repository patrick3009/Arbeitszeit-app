import { useEffect, useState } from 'react';
import { createBackup, restoreBackup } from '../lib/backup';
import { parseEuro, parseNumberDE, todayISO } from '../lib/calc';
import { getSettings, saveSettings } from '../lib/repo';
import { shareOrDownload } from '../lib/share';
import { StateSelect } from './StateSelect';

export function SettingsTab() {
  const [loaded, setLoaded] = useState(false);
  const [name, setName] = useState('');
  const [lastName, setLastName] = useState('');
  const [wage, setWage] = useState('');
  const [vacTotal, setVacTotal] = useState('');
  const [rate, setRate] = useState('');
  const [minH, setMinH] = useState('');
  const [msg, setMsg] = useState('');

  useEffect(() => {
    getSettings().then((s) => {
      setName(s.userName);
      setLastName(s.lastName);
      setWage(s.hourlyWageCents ? (s.hourlyWageCents / 100).toFixed(2).replace('.', ',') : '');
      setVacTotal(s.vacationDaysPerYear ? String(s.vacationDaysPerYear).replace('.', ',') : '');
      setRate((s.allowanceCents / 100).toFixed(2).replace('.', ','));
      setMinH(String(s.allowanceMinHours).replace('.', ','));
      setLoaded(true);
    });
  }, []);
  if (!loaded) return null;

  async function save(e: React.FormEvent) {
    e.preventDefault();
    const cents = parseEuro(rate);
    const hours = parseNumberDE(minH);
    const wageCents = wage.trim() === '' ? 0 : parseEuro(wage);
    const vac = vacTotal.trim() === '' ? 0 : parseNumberDE(vacTotal);
    if (cents === null || hours === null || wageCents === null || vac === null) {
      setMsg('Bitte gültige Zahlen eingeben.');
      return;
    }
    await saveSettings({ userName: name.trim(), lastName: lastName.trim(), hourlyWageCents: wageCents, vacationDaysPerYear: vac, allowanceCents: cents, allowanceMinHours: hours });
    setMsg('Gespeichert.');
  }

  return (
    <>
      <form className="card form" onSubmit={save}>
        <h2>Einstellungen</h2>
        <label className="field">
          <span>Dein Name (steht in der Excel-Datei)</span>
          <input value={name} onChange={(e) => setName(e.target.value)} autoComplete="name" />
        </label>
        <label className="field">
          <span>Nachname (für die PDF-Spesenabrechnung)</span>
          <input value={lastName} onChange={(e) => setLastName(e.target.value)} autoComplete="family-name" />
        </label>
        <label className="field">
          <span>Stundenlohn brutto (€)</span>
          <input inputMode="decimal" value={wage} onChange={(e) => setWage(e.target.value)} placeholder="z.B. 18,50" />
        </label>
        <label className="field">
          <span>Urlaubstage gesamt pro Jahr</span>
          <input inputMode="decimal" value={vacTotal} onChange={(e) => setVacTotal(e.target.value)} placeholder="z.B. 30" />
        </label>
        <div className="row">
          <label className="field">
            <span>Spesen pro Tag (€)</span>
            <input inputMode="decimal" value={rate} onChange={(e) => setRate(e.target.value)} />
          </label>
          <label className="field">
            <span>Spesen ab Stunden</span>
            <input inputMode="decimal" value={minH} onChange={(e) => setMinH(e.target.value)} />
          </label>
        </div>
        <StateSelect />
        <button className="btn btn-primary" type="submit">Speichern</button>
        {msg && <p className="hint">{msg}</p>}
      </form>
      <div className="card">
        <h2>Datensicherung</h2>
        <p className="hint">
          Deine Daten liegen nur auf diesem iPhone. Sichere sie ab und zu, z.B. in iCloud Drive oder per Mail.
        </p>
        <button
          className="btn btn-secondary wide"
          onClick={async () => shareOrDownload(await createBackup(), `Arbeitszeit_Sicherung_${todayISO()}.json`, 'application/json')}
        >
          Sicherung erstellen
        </button>
        <label className="btn btn-secondary wide file-btn">
          Sicherung einspielen
          <input
            type="file"
            accept="application/json,.json"
            hidden
            onChange={async (e) => {
              const f = e.target.files?.[0];
              e.target.value = '';
              if (!f) return;
              try {
                const r = await restoreBackup(f);
                setMsg(`Sicherung eingespielt: ${r.work} Einträge.`);
              } catch (err) {
                setMsg('Fehler: ' + (err as Error).message);
              }
            }}
          />
        </label>
      </div>
    </>
  );
}
