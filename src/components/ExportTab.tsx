import { useLiveQuery } from 'dexie-react-hooks';
import { useEffect, useState } from 'react';
import { formatDateDE, formatDuration, formatEuro, monthRange, parseEuro, parseNumberDE, qualifiesForAllowance, summarizeDays, weekdayDE } from '../lib/calc';
import { buildWorkbook, exportFileName } from '../lib/export';
import { buildPdf } from '../lib/pdf';
import { getSettings, listVacation, listWork, saveSettings } from '../lib/repo';
import { shareOrDownload } from '../lib/share';
import { currentYM, shiftYM, ymLabel } from './MonthPicker';
import { StateSelect } from './StateSelect';

type Preset = 'this' | 'last' | 'custom';

export function ExportTab() {
  const thisM = currentYM();
  const lastM = shiftYM(thisM, -1);
  const [preset, setPreset] = useState<Preset>('this');
  const [custom, setCustom] = useState(() => monthRange(thisM.year, thisM.month));
  const range = preset === 'this' ? monthRange(thisM.year, thisM.month) : preset === 'last' ? monthRange(lastM.year, lastM.month) : custom;
  const [status, setStatus] = useState('');
  const [busy, setBusy] = useState(false);
  const settings = useLiveQuery(getSettings, []);
  const [rate, setRate] = useState('');
  const [lastName, setLastName] = useState<string | null>(null);
  const [wage, setWage] = useState<string | null>(null);
  const [vacTotal, setVacTotal] = useState<string | null>(null);
  useEffect(() => {
    if (settings && rate === '') setRate((settings.allowanceCents / 100).toFixed(2).replace('.', ','));
    if (settings && lastName === null) setLastName(settings.lastName);
    if (settings && wage === null) setWage(settings.hourlyWageCents ? (settings.hourlyWageCents / 100).toFixed(2).replace('.', ',') : '');
    if (settings && vacTotal === null) setVacTotal(settings.vacationDaysPerYear ? String(settings.vacationDaysPerYear).replace('.', ',') : '');
  }, [settings, rate, lastName, wage, vacTotal]);
  const vacTotalNum = (vacTotal ?? '').trim() === '' ? 0 : parseNumberDE(vacTotal ?? '');
  const wageCents = (wage ?? '').trim() === '' ? 0 : parseEuro(wage ?? '');

  const work = useLiveQuery(() => listWork(range.from, range.to), [range.from, range.to]);
  const yearStart = `${range.from.slice(0, 4)}-01-01`;
  const vacation = useLiveQuery(() => listVacation(yearStart, range.to), [yearStart, range.to]);
  const days = work ? summarizeDays(work) : [];
  const minH = settings?.allowanceMinHours ?? 8;
  const allowDays = days.filter((d) => qualifiesForAllowance(d, minH));
  const rateCents = parseEuro(rate);
  const running = work ? work.length - days.reduce((s, d) => s + d.entries.length, 0) : 0;

  async function doExport(kind: 'xlsx' | 'pdf') {
    if (!work || !settings || rateCents === null) return;
    const name = (lastName ?? '').trim();
    if (kind === 'pdf' && !name) {
      setStatus('Bitte zuerst deinen Nachnamen eintragen.');
      return;
    }
    if (vacTotalNum === null) {
      setStatus('Bitte eine gültige Zahl für die Urlaubstage eingeben.');
      return;
    }
    if (wageCents === null) {
      setStatus('Bitte einen gültigen Stundenlohn eingeben, z.B. 18,50.');
      return;
    }
    setBusy(true);
    setStatus('');
    try {
      await saveSettings({ allowanceCents: rateCents, lastName: name, hourlyWageCents: wageCents, vacationDaysPerYear: vacTotalNum });
      const vacationDates = (vacation ?? []).map((v) => v.date);
      const common = { from: range.from, to: range.to, work, allowanceCents: rateCents, allowanceMinHours: minH, vacationDates, state: settings.state };
      const res =
        kind === 'xlsx'
          ? await shareOrDownload(await buildWorkbook({ ...common, userName: settings.userName || name, hourlyWageCents: wageCents, vacationDaysPerYear: vacTotalNum }), exportFileName(settings.userName || name, range.from, range.to))
          : await shareOrDownload(await buildPdf({ ...common, lastName: name }), exportFileName(name, range.from, range.to, 'pdf').replace('Arbeitszeit_Spesen', 'Spesenabrechnung'), 'application/pdf');
      const label = kind === 'xlsx' ? 'Excel-Datei' : 'PDF';
      setStatus(res === 'downloaded' ? `${label} wurde heruntergeladen.` : res === 'shared' ? `${label} geteilt.` : '');
    } catch (e) {
      setStatus('Export fehlgeschlagen: ' + (e as Error).message);
    } finally {
      setBusy(false);
    }
  }

  return (
    <>
      <div className="card">
        <h2>Zeitraum</h2>
        <div className="segmented">
          <button className={preset === 'this' ? 'active' : ''} onClick={() => setPreset('this')}>{ymLabel(thisM)}</button>
          <button className={preset === 'last' ? 'active' : ''} onClick={() => setPreset('last')}>{ymLabel(lastM)}</button>
          <button className={preset === 'custom' ? 'active' : ''} onClick={() => setPreset('custom')}>Eigener</button>
        </div>
        {preset === 'custom' && (
          <div className="row">
            <label className="field">
              <span>Von</span>
              <input type="date" value={custom.from} onChange={(e) => setCustom({ ...custom, from: e.target.value })} />
            </label>
            <label className="field">
              <span>Bis</span>
              <input type="date" value={custom.to} onChange={(e) => setCustom({ ...custom, to: e.target.value })} />
            </label>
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
      </div>

      <div className="card">
        <h2>Spesen</h2>
        <label className="field">
          <span>Spesen pro Tag in € (ab {minH} Stunden)</span>
          <input inputMode="decimal" value={rate} onChange={(e) => setRate(e.target.value)} />
        </label>
        {rateCents === null && <p className="error">Bitte einen gültigen Betrag eingeben, z.B. 12,00.</p>}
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
      </div>

      <div className="card">
        <label className="field">
          <span>Nachname (steht oben auf der Spesenabrechnung)</span>
          <input value={lastName ?? ''} onChange={(e) => setLastName(e.target.value)} autoComplete="family-name" />
        </label>
        <label className="field" style={{ marginTop: 12 }}>
          <span>Stundenlohn brutto in € (für den Lohn in der Excel-Datei)</span>
          <input inputMode="decimal" value={wage ?? ''} onChange={(e) => setWage(e.target.value)} placeholder="z.B. 18,50" />
        </label>
        <label className="field" style={{ marginTop: 12 }}>
          <span>Urlaubstage gesamt pro Jahr (für den Resturlaub)</span>
          <input inputMode="decimal" value={vacTotal ?? ''} onChange={(e) => setVacTotal(e.target.value)} placeholder="z.B. 30" />
        </label>
        <div style={{ marginTop: 12 }}>
          <StateSelect />
        </div>
      </div>

      {running > 0 && <p className="hint">Ein noch laufender Tag wird erst nach „Feierabend“ exportiert.</p>}
      <button className="btn btn-primary wide" onClick={() => doExport('pdf')} disabled={busy || !work || rateCents === null || range.from > range.to}>
        {busy ? 'Wird erstellt …' : 'Spesenabrechnung als PDF'}
      </button>
      <button className="btn btn-primary wide" onClick={() => doExport('xlsx')} disabled={busy || !work || rateCents === null || range.from > range.to}>
        {busy ? 'Wird erstellt …' : 'Als Excel-Datei exportieren'}
      </button>
      {status && <p className="hint">{status}</p>}
    </>
  );
}
