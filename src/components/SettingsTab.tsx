import { useEffect, useState } from 'react';
import { createBackup, restoreBackup } from '../lib/backup';
import { parseEuro, parseNumberDE, todayISO } from '../lib/calc';
import { deleteAllData, getSettings, saveSettings } from '../lib/repo';
import { shareOrDownload } from '../lib/share';
import { Sheet } from './Sheet';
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
  const [confirmDelete, setConfirmDelete] = useState(false);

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
        <div>
          <h2 style={{ marginBottom: 4 }}>Info zu deiner Person</h2>
          <p className="hint" style={{ marginTop: 0 }}>Deine Daten werden nur lokal gespeichert.</p>
        </div>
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
      <div className="card">
        <h2>Daten löschen</h2>
        <p className="hint">Löscht alle Arbeitstage und Urlaubstage auf diesem iPhone, z.B. für ein neues Jahr.</p>
        <button className="btn btn-danger wide" onClick={() => setConfirmDelete(true)}>Alle Daten löschen</button>
      </div>
      {confirmDelete && <DeleteAllSheet onClose={() => setConfirmDelete(false)} onDone={(m) => { setConfirmDelete(false); setMsg(m); }} />}
    </>
  );
}

function DeleteAllSheet({ onClose, onDone }: { onClose: () => void; onDone: (msg: string) => void }) {
  const [backupDone, setBackupDone] = useState(false);
  const [alsoSettings, setAlsoSettings] = useState(false);
  const [busy, setBusy] = useState(false);
  return (
    <Sheet title="Alle Daten löschen?" onClose={onClose}>
      <div className="form">
        <p>Alle Arbeitstage und Urlaubstage werden endgültig gelöscht. Das lässt sich nicht rückgängig machen.</p>
        <p className="hint">Möchtest du vorher ein Backup erstellen? Mit der Sicherungsdatei kannst du alles später wieder einspielen.</p>
        <button
          type="button"
          className="btn btn-secondary"
          onClick={async () => {
            const res = await shareOrDownload(await createBackup(), `Arbeitszeit_Sicherung_${todayISO()}.json`, 'application/json');
            if (res !== 'cancelled') setBackupDone(true);
          }}
        >
          {backupDone ? '✓ Backup erstellt' : 'Vorher Backup erstellen'}
        </button>
        <label className="check">
          <input type="checkbox" checked={alsoSettings} onChange={(e) => setAlsoSettings(e.target.checked)} />
          <span>Auch Einstellungen löschen (Name, Stundenlohn, Spesensatz …)</span>
        </label>
        <div className="actions">
          <button type="button" className="btn btn-secondary" onClick={onClose}>Abbrechen</button>
          <button
            type="button"
            className="btn btn-danger-solid"
            disabled={busy}
            onClick={async () => {
              setBusy(true);
              await deleteAllData(alsoSettings);
              if (alsoSettings) window.location.reload();
              else onDone('Alle Daten wurden gelöscht.');
            }}
          >
            {backupDone ? 'Jetzt löschen' : 'Ohne Backup löschen'}
          </button>
        </div>
      </div>
    </Sheet>
  );
}
