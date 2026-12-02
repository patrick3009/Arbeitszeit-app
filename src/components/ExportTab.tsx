import { useLiveQuery } from 'dexie-react-hooks';
import { useState } from 'react';
import { formatDateDE, formatDuration, formatEuro, monthRange, qualifiesForAllowance, summarizeDays, todayISO } from '../lib/calc';
import { buildWorkbook, exportFileName, type ExportInput } from '../lib/export';
import { buildPdf } from '../lib/pdf';
import { getSettings, listVacation, listWork } from '../lib/repo';
import { shareOrDownload } from '../lib/share';
import type { Settings } from '../lib/types';
import { MonthPicker, currentYM, type YM } from './MonthPicker';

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

function resultText(res: 'shared' | 'downloaded' | 'cancelled', label: string) {
  return res === 'downloaded' ? `${label} wurde heruntergeladen.` : res === 'shared' ? `${label} geteilt.` : '';
}

/** Nachname für die Spesenabrechnung: eigenes Feld, sonst letztes Wort des Namens. */
function lastNameOf(s: Settings): string {
  return (s.lastName || s.userName.trim().split(/\s+/).pop() || '').trim();
}

const HINT_SETTINGS = 'Spesensatz, Name, Stundenlohn, Urlaubstage und Bundesland stellst du unter „Mehr“ ein.';

function SpesenCard({ settings }: { settings: Settings }) {
  const [mode, setMode] = useState<'month' | 'week'>('month');
  const [ym, setYm] = useState<YM>(currentYM);
  const range = mode === 'week' ? currentWeek() : monthRange(ym.year, ym.month);
  const { work, vacationDates } = useExportData(range.from, range.to);
  const [status, setStatus] = useState('');
  const [busy, setBusy] = useState(false);
  const days = work ? summarizeDays(work) : [];
  const allowDays = days.filter((d) => qualifiesForAllowance(d, settings.allowanceMinHours)).length;

  async function run() {
    if (!work || !vacationDates) return;
    const name = lastNameOf(settings);
    if (!name) return setStatus('Bitte zuerst unter „Mehr“ deinen Nachnamen eintragen.');
    setBusy(true);
    setStatus('');
    try {
      const buf = await buildPdf({
        from: range.from, to: range.to, work, allowanceCents: settings.allowanceCents, allowanceMinHours: settings.allowanceMinHours,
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
      <h2>Spesen</h2>
      <div className="segmented">
        <button className={mode === 'month' ? 'active' : ''} onClick={() => setMode('month')}>Ganzer Monat</button>
        <button className={mode === 'week' ? 'active' : ''} onClick={() => setMode('week')}>Aktuelle Woche</button>
      </div>
      {mode === 'month' ? (
        <MonthPicker value={ym} onChange={setYm} />
      ) : (
        <p className="range-label">{formatDateDE(range.from)} – {formatDateDE(range.to)}</p>
      )}
      <div className="summary total">
        <span>{allowDays} Tage mit Spesen</span>
        <strong>{formatEuro(allowDays * settings.allowanceCents)}</strong>
      </div>
      <button className="btn btn-primary wide" onClick={run} disabled={busy || !work}>
        {busy ? 'Wird erstellt …' : 'als PDF exportieren'}
      </button>
      {status && <p className="hint">{status}</p>}
    </div>
  );
}

function ArbeitszeitCard({ settings }: { settings: Settings }) {
  const [mode, setMode] = useState<'month' | 'year'>('month');
  const [ym, setYm] = useState<YM>(currentYM);
  const [year, setYear] = useState(() => new Date().getFullYear());
  const range = mode === 'year' ? { from: `${year}-01-01`, to: `${year}-12-31` } : monthRange(ym.year, ym.month);
  const { work, vacationDates } = useExportData(range.from, range.to);
  const [status, setStatus] = useState('');
  const [busy, setBusy] = useState(false);
  const days = work ? summarizeDays(work) : [];

  async function run(kind: 'xlsx' | 'pdf') {
    if (!work || !vacationDates) return;
    setBusy(true);
    setStatus('');
    try {
      const name = settings.userName || settings.lastName;
      const input: ExportInput = {
        from: range.from, to: range.to, work, userName: name,
        allowanceCents: settings.allowanceCents, allowanceMinHours: settings.allowanceMinHours,
        hourlyWageCents: settings.hourlyWageCents, vacationDaysPerYear: settings.vacationDaysPerYear, vacationDates, state: settings.state,
      };
      if (kind === 'xlsx') {
        setStatus(resultText(await shareOrDownload(await buildWorkbook(input), exportFileName(name, range.from, range.to)), 'Excel-Liste'));
      } else {
        const { buildTimesheetPdf } = await import('../lib/timesheetPdf');
        const file = exportFileName(name, range.from, range.to, 'pdf').replace('Arbeitszeit_Spesen', 'Arbeitszeit');
        setStatus(resultText(await shareOrDownload(await buildTimesheetPdf(input), file, 'application/pdf'), 'PDF'));
      }
    } catch (e) {
      setStatus('Export fehlgeschlagen: ' + (e as Error).message);
    } finally {
      setBusy(false);
    }
  }

  return (
    <div className="card">
      <h2>Arbeitszeit</h2>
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
        <dt>Liter getankt</dt>
        <dd>{days.reduce((s, d) => s + d.fuelLiters, 0).toLocaleString('de-DE', { maximumFractionDigits: 2 })} l</dd>
      </dl>
      <button className="btn btn-primary wide" onClick={() => run('xlsx')} disabled={busy || !work}>
        {busy ? 'Wird erstellt …' : 'als Excel-Liste exportieren'}
      </button>
      <button className="btn btn-primary wide" onClick={() => run('pdf')} disabled={busy || !work}>
        {busy ? 'Wird erstellt …' : 'als PDF exportieren'}
      </button>
      {status && <p className="hint">{status}</p>}
    </div>
  );
}

export function ExportTab() {
  const settings = useLiveQuery(getSettings, []);
  const running = useLiveQuery(() => listWork('0000-01-01', '9999-12-31').then((w) => w.some((e) => !e.end)), [], false);
  if (!settings) return null;
  return (
    <>
      {running && <p className="hint">Ein noch laufender Tag wird erst nach „Feierabend“ exportiert.</p>}
      <SpesenCard settings={settings} />
      <ArbeitszeitCard settings={settings} />
      <p className="hint">{HINT_SETTINGS}</p>
    </>
  );
}
