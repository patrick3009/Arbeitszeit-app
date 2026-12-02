import { useLiveQuery } from 'dexie-react-hooks';
import { useEffect, useState } from 'react';
import {
  formatDateDE, formatDuration, formatEuro, monthRange, nowHHMM, parseNumberDE, qualifiesForAllowance,
  summarizeDays, todayISO, toMinutes, weekdayDE, workMinutes, listDates, isWeekend,
} from '../lib/calc';
import {
  addVacationRange, addWork, deleteVacation, deleteWork, getRunningWork, getSettings, getWork, listVacation, listWork, updateWork,
} from '../lib/repo';
import type { VacationDay, WorkEntry } from '../lib/types';
import { holidayName } from '../lib/holidays';
import { CityInput } from './CityInput';
import { MonthPicker, currentYM, type YM } from './MonthPicker';
import { Sheet } from './Sheet';

function useNow(intervalMs: number) {
  const [now, setNow] = useState(() => new Date());
  useEffect(() => {
    const t = setInterval(() => setNow(new Date()), intervalMs);
    return () => clearInterval(t);
  }, [intervalMs]);
  return now;
}

function runningMinutes(e: WorkEntry, now: Date): number {
  const [y, m, d] = e.date.split('-').map(Number);
  const s = toMinutes(e.start);
  const start = new Date(y, m - 1, d, Math.floor(s / 60), s % 60);
  return Math.max(0, Math.floor((now.getTime() - start.getTime()) / 60000));
}

function Stopwatch({ onStopped }: { onStopped: (e: WorkEntry) => void }) {
  const running = useLiveQuery(getRunningWork, [], undefined);
  const now = useNow(15_000);

  if (running) {
    return (
      <div className="card timer running">
        <div className="timer-label">Arbeitsbeginn {running.start} Uhr</div>
        <div className="timer-value">{formatDuration(runningMinutes(running, now))}</div>
        <button
          className="btn btn-stop"
          onClick={async () => {
            await updateWork(running.id, { end: nowHHMM() });
            const e = await getWork(running.id);
            if (e) onStopped(e);
          }}
        >
          Feierabend
        </button>
      </div>
    );
  }
  return (
    <div className="card timer">
      <button
        className="btn btn-start"
        onClick={() =>
          addWork({ date: todayISO(), start: nowHHMM(), end: null, breakMinutes: 0, cities: '', fueled: false, fuelLiters: null, note: '' })
        }
      >
        Arbeitsbeginn jetzt
      </button>
    </div>
  );
}

function WorkForm({ entry, onClose }: { entry?: WorkEntry; onClose: () => void }) {
  const [date, setDate] = useState(entry?.date ?? todayISO());
  const [start, setStart] = useState(entry?.start ?? '07:00');
  const [end, setEnd] = useState(entry?.end ?? (entry ? '' : '16:00'));
  const [brk, setBrk] = useState(String(entry?.breakMinutes ?? 30));
  const [cities, setCities] = useState(entry?.cities ?? '');
  const [fueled, setFueled] = useState(entry?.fueled ?? false);
  const [liters, setLiters] = useState(entry?.fuelLiters != null ? String(entry.fuelLiters).replace('.', ',') : '');
  const [note, setNote] = useState(entry?.note ?? '');
  const [vacation, setVacation] = useState(false);
  const [vacFrom, setVacFrom] = useState(date);
  const [vacTo, setVacTo] = useState(date);
  const [vacMsg, setVacMsg] = useState('');
  const settings = useLiveQuery(getSettings, []);
  const state = settings?.state ?? '';
  const vacDays = vacFrom && vacTo && vacFrom <= vacTo ? listDates(vacFrom, vacTo).filter((d) => !isWeekend(d) && !holidayName(d, state)).length : 0;
  const breakMinutes = Math.max(0, parseInt(brk, 10) || 0);
  const preview = end ? workMinutes({ start, end, breakMinutes }) : null;

  async function save(e: React.FormEvent) {
    e.preventDefault();
    const data = {
      date, start, end: end || null, breakMinutes,
      cities: cities.split(',').map((c) => c.trim()).filter(Boolean).join(', '),
      fueled, fuelLiters: fueled ? parseNumberDE(liters) : null, note: note.trim(),
    };
    if (entry) await updateWork(entry.id, data);
    else await addWork(data);
    onClose();
  }

  async function saveVacation() {
    if (!vacFrom || !vacTo || vacFrom > vacTo) {
      setVacMsg('Bitte Anfang und Ende prüfen.');
      return;
    }
    await addVacationRange(vacFrom, vacTo, state);
    onClose();
  }

  if (vacation) {
    return (
      <Sheet title="Urlaub eintragen" onClose={onClose}>
        <div className="form">
          <div className="row">
            <label className="field">
              <span>Anfang Urlaub</span>
              <input type="date" value={vacFrom} onChange={(e) => { setVacFrom(e.target.value); if (vacTo < e.target.value) setVacTo(e.target.value); }} />
            </label>
            <label className="field">
              <span>Ende Urlaub</span>
              <input type="date" value={vacTo} min={vacFrom} onChange={(e) => setVacTo(e.target.value)} />
            </label>
          </div>
          <p className="hint">{vacDays} Urlaubstag{vacDays === 1 ? '' : 'e'} (Wochenenden und Feiertage zählen nicht{state ? '' : ', Bundesland unter „Mehr“ einstellen'})</p>
          {vacMsg && <p className="error">{vacMsg}</p>}
          <div className="actions">
            <button type="button" className="btn btn-secondary" onClick={() => setVacation(false)}>Zurück</button>
            <button type="button" className="btn btn-primary" onClick={saveVacation} disabled={vacDays === 0}>Urlaub speichern</button>
          </div>
        </div>
      </Sheet>
    );
  }

  return (
    <Sheet title={entry ? 'Tag bearbeiten' : 'Arbeitstag eintragen'} onClose={onClose}>
      <form onSubmit={save} className="form">
        <label className="field">
          <span>Datum</span>
          <input type="date" required value={date} onChange={(e) => setDate(e.target.value)} />
        </label>
        {!entry && (
          <button type="button" className="btn btn-vacation" onClick={() => { setVacFrom(date); setVacTo(date); setVacation(true); }}>
            🏖 Urlaub
          </button>
        )}
        <div className="row">
          <label className="field">
            <span>Arbeitsbeginn</span>
            <input type="time" required value={start} onChange={(e) => setStart(e.target.value)} />
          </label>
          <label className="field">
            <span>Arbeitsende</span>
            <input type="time" value={end} onChange={(e) => setEnd(e.target.value)} />
          </label>
        </div>
        <label className="field">
          <span>Pause (Minuten)</span>
          <input type="number" inputMode="numeric" min={0} step={5} value={brk} onChange={(e) => setBrk(e.target.value)} />
        </label>
        <label className="field">
          <span>Städte</span>
          <CityInput value={cities} onChange={setCities} />
        </label>
        <div className="field">
          <span>Getankt</span>
          <div className="segmented">
            <button type="button" className={!fueled ? 'active' : ''} onClick={() => setFueled(false)}>Nein</button>
            <button type="button" className={fueled ? 'active' : ''} onClick={() => setFueled(true)}>Ja</button>
          </div>
        </div>
        {fueled && (
          <label className="field">
            <span>Wie viel Liter?</span>
            <input inputMode="decimal" value={liters} onChange={(e) => setLiters(e.target.value)} placeholder="z.B. 45,3" />
          </label>
        )}
        <label className="field">
          <span>Notiz</span>
          <textarea rows={2} value={note} onChange={(e) => setNote(e.target.value)} placeholder="optional" />
        </label>
        {preview !== null && <p className="hint">Arbeitszeit: {formatDuration(preview)}</p>}
        <div className="actions">
          {entry && (
            <button
              type="button"
              className="btn btn-danger"
              onClick={async () => {
                if (confirm('Diesen Eintrag löschen?')) {
                  await deleteWork(entry.id);
                  onClose();
                }
              }}
            >
              Löschen
            </button>
          )}
          <button type="submit" className="btn btn-primary">Speichern</button>
        </div>
      </form>
    </Sheet>
  );
}

export function WorkTab() {
  const [ym, setYm] = useState<YM>(currentYM);
  const { from, to } = monthRange(ym.year, ym.month);
  const entries = useLiveQuery(() => listWork(from, to), [from, to], []);
  const vacation = useLiveQuery(() => listVacation(from, to), [from, to], [] as VacationDay[]);
  const settings = useLiveQuery(getSettings, []);
  const [editing, setEditing] = useState<WorkEntry | 'new' | null>(null);

  const days = summarizeDays(entries);
  const state = settings?.state ?? '';
  const holidays = new Map(listDates(from, to).flatMap((dt) => {
    const n = holidayName(dt, state);
    return n ? [[dt, n] as const] : [];
  }));
  const dates = [...new Set([...days.map((d) => d.date), ...vacation.map((v) => v.date), ...holidays.keys()])].sort().reverse();
  const dayByDate = new Map(days.map((d) => [d.date, d]));
  const vacByDate = new Map(vacation.map((v) => [v.date, v]));
  const running = entries.filter((e) => !e.end);
  const total = days.reduce((s, d) => s + d.workMinutes, 0);
  const minH = settings?.allowanceMinHours ?? 8;
  const allowDays = days.filter((d) => qualifiesForAllowance(d, minH)).length;

  return (
    <>
      <Stopwatch onStopped={setEditing} />
      <MonthPicker value={ym} onChange={setYm} />
      <div className="summary">
        <span>{days.length} Tage · {allowDays} mit Spesen{vacation.length ? ` · ${vacation.length} Urlaub` : ''}</span>
        <strong>{formatDuration(total)}</strong>
      </div>
      {dates.length === 0 && running.length === 0 && <p className="empty">Noch keine Einträge in diesem Monat.</p>}
      {dates.map((date) => {
        const d = dayByDate.get(date);
        const vac = vacByDate.get(date);
        const spesen = d ? qualifiesForAllowance(d, minH) : false;
        return (
          <div key={date} className="day">
            <div className="day-head">
              <span>{weekdayDE(date)}, {formatDateDE(date)}</span>
              <span>{d ? formatDuration(d.workMinutes) : ''}</span>
            </div>
            {holidays.has(date) && !d && (
              <div className="item item-holiday">
                <div>
                  <div className="item-main">🎉 Feiertag</div>
                  <div className="item-sub">{holidays.get(date)}</div>
                </div>
              </div>
            )}
            {vac && !holidays.has(date) && (
              <button
                className="item item-vacation"
                onClick={async () => {
                  if (confirm(`Urlaub am ${formatDateDE(date)} löschen?`)) await deleteVacation(vac.id);
                }}
              >
                <div>
                  <div className="item-main">🏖 Urlaub</div>
                  <div className="item-sub">Antippen zum Löschen</div>
                </div>
              </button>
            )}
            {d?.entries.map((e) => (
              <button key={e.id} className="item" onClick={() => setEditing(e)}>
                <div>
                  <div className="item-main">{e.start} – {e.end} Uhr{e.breakMinutes ? ` · ${e.breakMinutes} Min. Pause` : ''}</div>
                  <div className="item-sub">
                    {[e.cities, e.fueled ? `⛽ ${e.fuelLiters != null ? e.fuelLiters.toLocaleString('de-DE') + ' l' : 'getankt'}` : '', e.note]
                      .filter(Boolean).join(' · ') || 'Keine Städte eingetragen'}
                  </div>
                </div>
                <div className="item-value">{formatDuration(workMinutes(e))}</div>
              </button>
            ))}
            {d && spesen && (
              <div className="badge">Spesen{settings ? `: ${formatEuro(settings.allowanceCents)}` : ''} ({formatDuration(d.spanMinutes)} Beginn bis Ende)</div>
            )}
          </div>
        );
      })}
      <button className="fab" onClick={() => setEditing('new')} aria-label="Arbeitstag eintragen">+</button>
      {editing && <WorkForm entry={editing === 'new' ? undefined : editing} onClose={() => setEditing(null)} />}
    </>
  );
}
