// Arbeitszeit-Liste als PDF: gleiche Inhalte wie die Excel-Liste, eine Seite pro Monat (A4 hoch).
import type { jsPDF as JsPDF } from 'jspdf';
import { formatDateDE, listDates, qualifiesForAllowance, summarizeDays } from './calc';
import { countedVacation, monthsInRange, type ExportInput } from './export';
import { holidayName } from './holidays';

const WEEKDAYS = ['Sonntag', 'Montag', 'Dienstag', 'Mittwoch', 'Donnerstag', 'Freitag', 'Samstag'];
type RGB = [number, number, number];
const BLUE: RGB = [31, 78, 121];
const LIGHT: RGB = [221, 235, 247];
const WEEKEND: RGB = [237, 237, 237];
const VACATION: RGB = [226, 240, 217];
const HOLIDAY: RGB = [252, 228, 214];

// Spalten: Breite in pt und Ausrichtung
const COLS: { header: string; w: number; align: 'left' | 'center' | 'right' }[] = [
  { header: 'Tag', w: 66, align: 'left' },
  { header: 'Datum', w: 62, align: 'center' },
  { header: 'Beginn', w: 44, align: 'center' },
  { header: 'Ende', w: 44, align: 'center' },
  { header: 'Städte', w: 140, align: 'center' },
  { header: 'Liter getankt', w: 60, align: 'center' },
  { header: 'Arbeitszeit', w: 56, align: 'center' },
  { header: 'Spesen', w: 52, align: 'center' },
];
const LEFT = 36;
const ROW_H = 14.2;
const TABLE_W = COLS.reduce((s, c) => s + c.w, 0);

const num = (n: number, digits = 2) => n.toLocaleString('de-DE', { minimumFractionDigits: digits, maximumFractionDigits: digits });
const round2 = (n: number) => Math.round(n * 100) / 100;

function drawRow(doc: JsPDF, y: number, cells: string[], opts: { fill?: RGB; bold?: boolean; header?: boolean } = {}) {
  let x = LEFT;
  if (opts.fill) {
    doc.setFillColor(...opts.fill);
    doc.rect(LEFT, y, TABLE_W, ROW_H, 'F');
  }
  doc.setDrawColor(191);
  doc.setLineWidth(0.4);
  COLS.forEach((c, i) => {
    doc.rect(x, y, c.w, ROW_H, 'S');
    const text = cells[i] ?? '';
    if (text) {
      doc.setFont('helvetica', opts.bold || i === 0 ? 'bold' : 'normal');
      doc.setTextColor(opts.header ? 255 : 0);
      const fitted = (doc.splitTextToSize(text, c.w - 6) as string[])[0];
      const tx = c.align === 'left' ? x + 3 : c.align === 'right' ? x + c.w - 3 : x + c.w / 2;
      doc.text(fitted, tx, y + ROW_H - 4.2, { align: c.align });
    }
    x += c.w;
  });
  doc.setTextColor(0);
}

export async function buildTimesheetPdf(input: ExportInput, jsPDFCtor?: typeof JsPDF): Promise<ArrayBuffer> {
  const Ctor = jsPDFCtor ?? (await import('jspdf')).jsPDF;
  const doc = new Ctor({ orientation: 'portrait', unit: 'pt', format: 'a4' });
  doc.setProperties({ title: 'Arbeitszeit', author: input.userName });
  const all = summarizeDays(input.work);
  const vacation = countedVacation(input.vacationDates, input.state);
  const vacSet = new Set(vacation);
  const rate = input.allowanceCents / 100;
  const minHours = input.allowanceMinHours;

  monthsInRange(input.from, input.to).forEach((month, pageIndex) => {
    if (pageIndex > 0) doc.addPage();
    const workDays = all.filter((d) => d.date >= month.from && d.date <= month.to);
    const byDate = new Map(workDays.map((d) => [d.date, d]));

    // Kopf: Name und Monat
    doc.setFontSize(9);
    doc.setFont('helvetica', 'bold');
    doc.setTextColor(89);
    doc.text('Name', LEFT, 46);
    doc.text('Monat', LEFT + 300, 46);
    doc.setTextColor(0);
    doc.setFontSize(13);
    doc.text(input.userName, LEFT + 32, 46);
    doc.text(month.label, LEFT + 334, 46);

    doc.setFontSize(8.5);
    let y = 66;
    drawRow(doc, y, COLS.map((c) => c.header), { fill: BLUE, bold: true, header: true });
    y += ROW_H;

    const dates = listDates(month.from, month.to);
    dates.forEach((date, i) => {
      const d = byDate.get(date);
      const holiday = !d && holidayName(date, input.state);
      const isVacation = !d && !holiday && vacSet.has(date);
      const [yy, mm, dd] = date.split('-').map(Number);
      const wd = new Date(yy, mm - 1, dd).getDay();
      const fill = holiday ? HOLIDAY : isVacation ? VACATION : wd === 0 || wd === 6 ? WEEKEND : undefined;
      drawRow(
        doc,
        y,
        [
          WEEKDAYS[wd],
          formatDateDE(date),
          d?.start ?? '',
          d?.end ?? '',
          d ? d.cities : holiday ? 'Feiertag' : isVacation ? 'Urlaub' : '',
          d?.fueled && d.fuelLiters ? `${num(d.fuelLiters)} l` : '',
          d ? `${num(d.workMinutes / 60)} h` : '',
          d ? `${num(qualifiesForAllowance(d, minHours) ? rate : 0)} €` : '',
        ],
        { fill },
      );
      y += ROW_H;
      if (wd === 0 && i < dates.length - 1) y += ROW_H; // Leerzeile nach jeder Woche
    });

    // Gesamt mit 3 Zeilen Abstand
    y += ROW_H * 3;
    const totalHours = round2(workDays.reduce((s, d) => s + round2(d.workMinutes / 60), 0));
    const totalLiters = round2(workDays.reduce((s, d) => s + (d.fueled ? d.fuelLiters : 0), 0));
    const totalAllowance = workDays.filter((d) => qualifiesForAllowance(d, minHours)).length * rate;
    drawRow(doc, y, ['Gesamt', '', '', '', '', `${num(totalLiters)} l`, `${num(totalHours)} h`, `${num(totalAllowance)} €`], { fill: LIGHT, bold: true });
    y += ROW_H * 2;

    // Zusammenfassung
    const taken = vacation.filter((d) => d.slice(0, 4) === month.key.slice(0, 4) && d <= month.to).length;
    const wage = input.hourlyWageCents / 100;
    const summary: [string, string][] = [
      ['Gesamt Arbeitszeit', `${num(totalHours)} h`],
      ['Arbeitstage', String(workDays.filter((d) => d.workMinutes > 0).length)],
      ['Urlaubstage genommen', String(taken)],
      ['Resturlaub', String(input.vacationDaysPerYear - taken)],
      ['Stundenlohn', `${num(wage)} €`],
      ['Lohn (brutto)', `${num(round2(totalHours * wage))} €`],
    ];
    const labelW = COLS[0].w + COLS[1].w;
    const valueW = COLS[2].w + COLS[3].w;
    for (const [label, value] of summary) {
      doc.setFillColor(...BLUE);
      doc.rect(LEFT, y, labelW, ROW_H, 'F');
      doc.setFillColor(...LIGHT);
      doc.rect(LEFT + labelW, y, valueW, ROW_H, 'F');
      doc.setFont('helvetica', 'bold');
      doc.setTextColor(255);
      doc.text(label, LEFT + 3, y + ROW_H - 4.2);
      doc.setTextColor(0);
      doc.text(value, LEFT + labelW + valueW - 3, y + ROW_H - 4.2, { align: 'right' });
      y += ROW_H;
    }
  });

  return doc.output('arraybuffer');
}
