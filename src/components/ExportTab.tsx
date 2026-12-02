import { useLiveQuery } from 'dexie-react-hooks';
import { useEffect, useState } from 'react';
import { formatDateDE, formatDuration, formatEuro, monthRange, parseEuro, qualifiesForAllowance, summarizeDays, weekdayDE } from '../lib/calc';
import { buildWorkbook, exportFileName } from '../lib/export';
import { getSettings, listWork, saveSettings } from '../lib/repo';
import { shareOrDownload } from '../lib/share';
import { currentYM, shiftYM, ymLabel } from './MonthPicker';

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
  useEffect(() => {
    if (settings && rate === '') setRate((settings.allowanceCents / 100).toFixed(2).replace('.', ','));
  }, [settings, rate]);

  const work = useLiveQuery(() => listWork(range.from, range.to), [range.from, range.to]);
  const days = work ? summarizeDays(work) : [];
  const minH = settings?.allowanceMinHours ?? 8;
  const allowDays = days.filter((d) => qualifiesForAllowance(d, minH));
  const rateCents = parseEuro(rate);
  const running = work ? work.length - days.reduce((s, d) => s + d.entries.length, 0) : 0;

  async function doExport() {
    if (!work || !settings || rateCents === null) return;
    setBusy(true);
    setStatus('');
    try {
      await saveSettings({ allowanceCents: rateCents });
      const buf = await buildWorkbook({
        userName: settings.userName, from: range.from, to: range.to, work,
        allowanceCents: rateCents, allowanceMinHours: minH,
      });
      const res = await shareOrDownload(buf, exportFileName(settings.userName, range.from, range.to));
      setStatus(res === 'downloaded' ? 'Die Excel-Datei wurde heruntergeladen.' : res === 'shared' ? 'Excel-Datei geteilt.' : '');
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
        {rateCents === null && <p className="error">Bitte einen gültigen Betrag eingeben, z.B. 14,00.</p>}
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

      {running > 0 && <p className="hint">Ein noch laufender Tag wird erst nach „Feierabend“ exportiert.</p>}
      <button className="btn btn-primary wide" onClick={doExport} disabled={busy || !work || rateCents === null || range.from > range.to}>
        {busy ? 'Wird erstellt …' : 'Als Excel-Datei exportieren'}
      </button>
      <button className="btn btn-secondary wide" disabled title="Kommt, sobald die Vorlage da ist">
        Als PDF exportieren (folgt)
      </button>
      {status && <p className="hint">{status}</p>}
    </>
  );
}
