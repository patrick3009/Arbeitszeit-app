const MONTHS = ['Januar', 'Februar', 'März', 'April', 'Mai', 'Juni', 'Juli', 'August', 'September', 'Oktober', 'November', 'Dezember'];

export interface YM {
  year: number;
  month: number; // 1-12
}

export function currentYM(): YM {
  const d = new Date();
  return { year: d.getFullYear(), month: d.getMonth() + 1 };
}

export function shiftYM({ year, month }: YM, delta: number): YM {
  const i = year * 12 + (month - 1) + delta;
  return { year: Math.floor(i / 12), month: (i % 12) + 1 };
}

export function ymLabel({ year, month }: YM) {
  return `${MONTHS[month - 1]} ${year}`;
}

export function MonthPicker({ value, onChange }: { value: YM; onChange: (v: YM) => void }) {
  return (
    <div className="month-picker">
      <button className="icon-btn" onClick={() => onChange(shiftYM(value, -1))} aria-label="Vorheriger Monat">‹</button>
      <span>{ymLabel(value)}</span>
      <button className="icon-btn" onClick={() => onChange(shiftYM(value, 1))} aria-label="Nächster Monat">›</button>
    </div>
  );
}
