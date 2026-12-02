import { useLiveQuery } from 'dexie-react-hooks';
import { useEffect, useState } from 'react';
import {
  formatDateDE, formatDuration, formatEuro, monthRange, parseEuro, parseNumberDE, qualifiesForAllowance, summarizeDays, todayISO, weekdayDE,
} from '../lib/calc';
import { buildWorkbook, exportFileName } from '../lib/export';
import { buildPdf } from '../lib/pdf';
import { getSettings, listVacation, listWork, saveSettings } from '../lib/repo';
import { shareOrDownload } from '../lib/share';
import { MonthPicker, currentYM, type YM } from './MonthPicker';
import { StateSelect } from './StateSelect';

/** Aktuelle Woche wie auf der Spesenvorlage: Sonntag bis Samstag. */
export function currentWeek(now = new Date()): { from: string; to: string } {
  const sunday = new Date(now.getFullYear(), now.getMonth(), now.getDate() - now.getDay());
  const saturday = new Date(sunday.getFullYear(), sunday.getMonth(), sunday.getDate() + 6);
  return { from: todayISO(sunday), to: todayISO(saturday) };
}

function useExportData(from: string, to: string) {
  const work = useLiveQuery(() => listWork(from, to), [from, to]);
  const yearStart = `${from.slice(0, 4)}-01-01`;
  const vacation = useLiveQuery(() => listVacation(yearStart, to), [yearStart, to]);
  return { work, vacationDates: vacation?.map((v) => v.date) };
}

function Status({ text }: { text: string }) {
  return text ? <p className="hint">{text}</p> : null;
}

function resultText(res: 'shared' | 'downloaded' | 'cancelled', label: string) {
  return res === 'downloaded' ? `${label} wurde heruntergeladen.` : res === 'shared' ? `${label} geteilt.` : '';
}

function PdfCard() {
  const settings = useLiveQuery(getSettings, []);
  const [mode, setMode] = useState<'month' | 'week'>('month');
  const [ym, setYm] = useState<YM>(currentYM);
  const range = mode === 'week' ? currentWeek() : monthRange(ym.year, ym.month);
  const { work, vacationDates } = useExportData(range.from, range.to);
  const [rate, setRate] = useState<string | null>(null);
  const [lastName, setLastName] = useState<string | null>(null);
  const [status, setStatus] = useState('');
  const [busy, setBusy] = useState(false);
  useEffect(() => {
    if (settings && rate === null) setRate((settings.allowanceCents / 100).toFixed(2).replace('.', ','));
    if (settings && lastName === null) setLastName(settings.lastName);
  }, [settings, rate, lastName]);

  const minH = settings?.allowanceMinHours ?? 8;
  const rateCents = parseEuro(rate ?? '');
  const days = work ? summarizeDays(work) : [];
  const allowDays = days.filter((d) => qualifiesForAllowance(d, minH));

  async function run() {
    if (!work || !settings || !vacationDates) return;
    const name = (lastName ?? '').trim();
    if (!name) return setStatus('Bitte zuerst deinen Nachnamen eintragen.');
    if (rateCents === null) return setStatus('Bitte einen gültigen Spesenbetrag eingeben, z.B. 12,00.');
    setBusy(true);
    setStatus('');
    try {
      await saveSettings({ allowanceCents: rateCents, lastName: name });
      const buf = await buildPdf({
        from: range.from, to: range.to, work, allowanceCents: rateCents, allowanceMinHours: minH,
        vacationDates, state: settings.state, lastName: name,
      });
      const file = exportFileName(name, range.from, range.to, 'pdf').replace('Arbeitszeit_Spesen', 'Spesenabrechnung');
      setStatus(resultText(await shareOrDownload(buf, file, 'application/pdf'), 'PDF'));
    } catch (e) {
      setStatus('Export fehlgeschlagen: ' + (e as Error).message);
    } finally {
      setBusy(false);
    }
  }

  return (
    <div className="card">
      <h2>Spesenabrechnung (PDF)</h2>
      <div className="segmented">
        <button className={mode === 'month' ? 'active' : ''} onClick={() => setMode('month')}>Ganzer Monat</button>
        <button className={mode === 'week' ? 'active' : ''} onClick={() => setMode('week')}>Aktuelle Woche</button>
      </div>
      {mode === 'month' ? (
        <MonthPicker value={ym} onChange={setYm} />
      ) : (
        <p className="range-label">{formatDateDE(range.from)} – {formatDateDE(range.to)}</p>
      )}
      <label className="field">
        <span>Spesen pro Tag in € (ab {minH} Stunden)</span>
        <input inputMode="decimal" value={rate ?? ''} onChange={(e) => setRate(e.target.value)} />
      </label>
      <ul className="allow-list">
        {allowDays.map((d) => (
          <li key={d.date}>
            <span>{weekdayDE(d.date)}, {formatDateDE(d.date)}{d.cities ? ` · ${d.cities}` : ''}</span>
            <span>{formatEuro(rateCents ?? 0)}</span>
          </li>
        ))}
        {allowDays.length === 0 && <li className="hint">Keine Tage mit {minH} Stunden oder mehr.</li>}
      </ul>
      <div className="summary total">
        <span>{allowDays.length} Tage</span>
        <strong>{formatEuro((rateCents ?? 0) * allowDays.length)}</strong>
      </div>
      <label className="field">
        <span>Nachname (steht oben auf der Spesenabrechnung)</span>
        <input value={lastName ?? ''} onChange={(e) => setLastName(e.target.value)} autoComplete="family-name" />
      </label>
      <button className="btn btn-primary wide" onClick={run} disabled={busy || !work}>
        {busy ? 'Wird erstellt …' : 'Spesenabrechnung als PDF'}
      </button>
      <Status text={status} />
    </div>
  );
}

function ExcelCard() {
  const settings = useLiveQuery(getSettings, []);
  const [mode, setMode] = useState<'month' | 'year'>('month');
  const [ym, setYm] = useState<YM>(currentYM);
  const [year, setYear] = useState(() => new Date().getFullYear());
  const range = mode === 'year' ? { from: `${year}-01-01`, to: `${year}-12-31` } : monthRange(ym.year, ym.month);
  const { work, vacationDates } = useExportData(range.from, range.to);
  const [wage, setWage] = useState<string | null>(null);
  const [vacTotal, setVacTotal] = useState<string | null>(null);
  const [status, setStatus] = useState('');
  const [busy, setBusy] = useState(false);
  useEffect(() => {
    if (settings && wage === null) setWage(settings.hourlyWageCents ? (settings.hourlyWageCents / 100).toFixed(2).replace('.', ',') : '');
    if (settings && vacTotal === null) setVacTotal(settings.vacationDaysPerYear ? String(settings.vacationDaysPerYear).replace('.', ',') : '');
  }, [settings, wage, vacTotal]);

  const days = work ? summarizeDays(work) : [];
  const wageCents = (wage ?? '').trim() === '' ? 0 : parseEuro(wage ?? '');
  const vacNum = (vacTotal ?? '').trim() === '' ? 0 : parseNumberDE(vacTotal ?? '');

  async function run() {
    if (!work || !settings || !vacationDates) return;
    if (wageCents === null) return setStatus('Bitte einen gültigen Stundenlohn eingeben, z.B. 18,50.');
    if (vacNum === null) return setStatus('Bitte eine gültige Zahl für die Urlaubstage eingeben.');
    setBusy(true);
    setStatus('');
    try {
      await saveSettings({ hourlyWageCents: wageCents, vacationDaysPerYear: vacNum });
      const name = settings.userName || settings.lastName;
      const buf = await buildWorkbook({
        from: range.from, to: range.to, work, userName: name,
        allowanceCents: settings.allowanceCents, allowanceMinHours: settings.allowanceMinHours,
        hourlyWageCents: wageCents, vacationDaysPerYear: vacNum, vacationDates, state: settings.state,
      });
      setStatus(resultText(await shareOrDownload(buf, exportFileName(name, range.from, range.to)), 'Excel-Datei'));
    } catch (e) {
      setStatus('Export fehlgeschlagen: ' + (e as Error).message);
    } finally {
      setBusy(false);
    }
  }

  return (
    <div className="card">
      <h2>Excel-Liste</h2>
      <div className="segmented">
        <button className={mode === 'month' ? 'active' : ''} onClick={() => setMode('month')}>Aktueller Monat</button>
        <button className={mode === 'year' ? 'active' : ''} onClick={() => setMode('year')}>Ganzes Jahr</button>
      </div>
      {mode === 'month' ? (
        <MonthPicker value={ym} onChange={setYm} />
      ) : (
        <div className="month-picker">
          <button className="icon-btn" onClick={() => setYear(year - 1)} aria-label="Vorheriges Jahr">‹</button>
          <span>{year}</span>
          <button className="icon-btn" onClick={() => setYear(year + 1)} aria-label="Nächstes Jahr">›</button>
        </div>
      )}
      <dl className="stats">
        <dt>Arbeitstage</dt>
        <dd>{days.length}</dd>
        <dt>Arbeitszeit</dt>
        <dd>{formatDuration(days.reduce((s, d) => s + d.workMinutes, 0))}</dd>
        <dt>Getankt</dt>
        <dd>{days.reduce((s, d) => s + d.fuelLiters, 0).toLocaleString('de-DE', { maximumFractionDigits: 2 })} l</dd>
      </dl>
      <label className="field">
        <span>Stundenlohn brutto in €</span>
        <input inputMode="decimal" value={wage ?? ''} onChange={(e) => setWage(e.target.value)} placeholder="z.B. 18,50" />
      </label>
      <label className="field" style={{ marginTop: 12 }}>
        <span>Urlaubstage gesamt pro Jahr</span>
        <input inputMode="decimal" value={vacTotal ?? ''} onChange={(e) => setVacTotal(e.target.value)} placeholder="z.B. 30" />
      </label>
      <div style={{ marginTop: 12 }}>
        <StateSelect />
      </div>
      <button className="btn btn-primary wide" onClick={run} disabled={busy || !work}>
        {busy ? 'Wird erstellt …' : mode === 'year' ? `Excel für ${year} exportieren` : 'Excel exportieren'}
      </button>
      <Status text={status} />
    </div>
  );
}

export function ExportTab() {
  const running = useLiveQuery(() => listWork('0000-01-01', '9999-12-31').then((w) => w.some((e) => !e.end)), [], false);
  return (
    <>
      {running && <p className="hint">Ein noch laufender Tag wird erst nach „Feierabend“ exportiert.</p>}
      <PdfCard />
      <ExcelCard />
    </>
  );
}
