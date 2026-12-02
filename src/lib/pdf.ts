// PDF-Export im Layout der Spesenabrechnungs-Vorlage (A4 quer, eine Seite pro Woche So–Sa).
// Koordinaten sind in Pixeln der eingescannten Vorlage (1169 × 827) angegeben und werden
// auf A4 quer (842 × 595 pt) umgerechnet.
import type { jsPDF as JsPDF } from 'jspdf';
import { formatDateDE, qualifiesForAllowance, summarizeDays, type DaySummary } from './calc';
import type { WorkEntry } from './types';
import { holidayName, type StateCode } from './holidays';

export interface PdfInput {
  lastName: string;
  from: string;
  to: string;
  work: WorkEntry[];
  allowanceCents: number;
  allowanceMinHours: number;
  vacationDates?: string[];
  state?: StateCode | '';
}

const MONTHS = ['Januar', 'Februar', 'März', 'April', 'Mai', 'Juni', 'Juli', 'August', 'September', 'Oktober', 'November', 'Dezember'];
const WEEKDAYS = ['Sonntag', 'Montag', 'Dienstag', 'Mittwoch', 'Donnerstag', 'Freitag', 'Samstag'];

const K = 842 / 1169;
const p = (px: number) => px * K;

// Tabellenraster der Vorlage
const COLS = [72, 165, 370, 815, 903, 992, 1088];
const TABLE_TOP = 140;
const HEAD_BOTTOM = 158;
const ROW_H = 70.6;
const TOTAL_H = 38;

function parseISO(iso: string): Date {
  const [y, m, d] = iso.split('-').map(Number);
  return new Date(y, m - 1, d);
}

function toISO(d: Date): string {
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
}

function addDays(d: Date, n: number): Date {
  return new Date(d.getFullYear(), d.getMonth(), d.getDate() + n);
}

export function monthLabel(from: string, to: string): string {
  const a = parseISO(from);
  const b = parseISO(to);
  if (a.getFullYear() === b.getFullYear() && a.getMonth() === b.getMonth()) return `${MONTHS[a.getMonth()]} ${a.getFullYear()}`;
  return `${formatDateDE(from)} – ${formatDateDE(to)}`;
}

/** Wochen (Sonntag bis Samstag) im Zeitraum, die mindestens einen Arbeitstag enthalten. */
export function weeksWithEntries(from: string, to: string, dayDates: string[]): string[][] {
  const start = parseISO(from);
  let sunday = addDays(start, -start.getDay());
  const weeks: string[][] = [];
  while (toISO(sunday) <= to) {
    const week = Array.from({ length: 7 }, (_, i) => toISO(addDays(sunday, i)));
    if (week.some((d) => d >= from && d <= to && dayDates.includes(d))) weeks.push(week);
    sunday = addDays(sunday, 7);
  }
  if (weeks.length === 0) {
    const s = addDays(start, -start.getDay());
    weeks.push(Array.from({ length: 7 }, (_, i) => toISO(addDays(s, i))));
  }
  return weeks;
}

function euro(cents: number): string {
  return (cents / 100).toLocaleString('de-DE', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) + ' €';
}

function drawPage(doc: JsPDF, input: PdfInput, week: string[], days: Map<string, DaySummary>) {
  const rate = input.allowanceCents;
  doc.setTextColor(0);
  doc.setDrawColor(0);

  // Kopf
  doc.setFont('helvetica', 'normal');
  doc.setFontSize(9);
  doc.text('Stand 01.01.2020', p(818), p(24));
  doc.text('Rev.01', p(985), p(24));
  doc.text('Abwesenheit von der Tätigkeitsstätte (Firmensitz):', p(258), p(44));
  doc.text('24 Std. =  24,-€', p(270), p(60));
  doc.text('8-24 Std. = 12,00 €', p(565), p(60));

  doc.setFontSize(12);
  doc.text('Spesenabrechnung für den Monat:', p(75), p(102));
  doc.text('Name:', p(762), p(102));
  doc.setLineWidth(0.5);
  doc.line(p(355), p(106), p(640), p(106));
  doc.line(p(818), p(106), p(1090), p(106));
  doc.setFont('helvetica', 'bold');
  doc.text(monthLabel(input.from, input.to), p(365), p(100));
  doc.text(input.lastName, p(826), p(100));

  // Tabellenrahmen
  const bottom = HEAD_BOTTOM + ROW_H * 7 + TOTAL_H;
  doc.setLineWidth(1);
  doc.rect(p(COLS[0]), p(TABLE_TOP), p(COLS[6] - COLS[0]), p(bottom - TABLE_TOP));
  doc.setLineWidth(0.6);
  for (const x of COLS.slice(1, -1)) doc.line(p(x), p(TABLE_TOP), p(x), p(bottom));
  doc.line(p(COLS[0]), p(HEAD_BOTTOM), p(COLS[6]), p(HEAD_BOTTOM));
  for (let i = 1; i <= 7; i++) doc.line(p(COLS[0]), p(HEAD_BOTTOM + ROW_H * i), p(COLS[6]), p(HEAD_BOTTOM + ROW_H * i));
  // In der Gesamtzeile gibt es keine Trennlinie zwischen Spalte 1 und 2
  doc.setDrawColor(255);
  doc.setLineWidth(1.2);
  doc.line(p(COLS[1]), p(HEAD_BOTTOM + ROW_H * 7) + 1.5, p(COLS[1]), p(bottom) - 1.5);
  doc.setDrawColor(0);

  // Spaltenköpfe
  doc.setFont('helvetica', 'normal');
  doc.setFontSize(9);
  const heads = ['Datum', 'ab Wohnort /  ab Firma', 'Reiseweg von / über / nach', 'Spesen', 'steuerfrei', 'steuerpflichtig'];
  heads.forEach((h, i) => doc.text(h, p(COLS[i] + 4), p(HEAD_BOTTOM - 4)));

  // Tageszeilen
  let total = 0;
  week.forEach((date, i) => {
    const top = HEAD_BOTTOM + ROW_H * i;
    const inRange = date >= input.from && date <= input.to;
    const day = inRange ? days.get(date) : undefined;

    doc.setFont('helvetica', 'normal');
    doc.setFontSize(9);
    doc.text(WEEKDAYS[i], p(COLS[0] + 4), p(top + 15));
    doc.text('von', p(COLS[1] + 4), p(top + 15));
    doc.text('Uhr', p(330), p(top + 15));
    doc.text('bis', p(COLS[1] + 4), p(top + 52));
    doc.text('Uhr', p(330), p(top + 52));

    if (inRange) {
      doc.setFont('helvetica', 'bold');
      doc.setFontSize(10);
      doc.text(formatDateDE(date), p(COLS[0] + 4), p(top + 40));
    }
    if (!day) {
      const holiday = inRange && holidayName(date, input.state ?? '');
      const label = holiday ? 'Feiertag' : inRange && input.vacationDates?.includes(date) ? 'Urlaub' : '';
      if (label) {
        doc.setFont('helvetica', 'normal');
        doc.setFontSize(10);
        doc.text(label, p(COLS[2] + 6), p(top + 18));
      }
      return;
    }

    doc.setFont('helvetica', 'bold');
    doc.setFontSize(11);
    doc.text(day.start, p(322), p(top + 15), { align: 'right' });
    doc.text(day.end, p(322), p(top + 52), { align: 'right' });

    if (day.cities) {
      doc.setFont('helvetica', 'normal');
      doc.setFontSize(10);
      const lines = (doc.splitTextToSize(day.cities, p(COLS[3] - COLS[2] - 12)) as string[]).slice(0, 4);
      doc.text(lines, p(COLS[2] + 6), p(top + 18), { lineHeightFactor: 1.25 });
    }

    if (qualifiesForAllowance(day, input.allowanceMinHours)) {
      total += rate;
      doc.setFont('helvetica', 'bold');
      doc.setFontSize(11);
      doc.text(euro(rate), p((COLS[3] + COLS[4]) / 2), p(top + 39), { align: 'center' });
    }
  });

  // Gesamtbetrag
  const totalTop = HEAD_BOTTOM + ROW_H * 7;
  doc.setFont('helvetica', 'normal');
  doc.setFontSize(10);
  doc.text('Gesamtbetrag', p(COLS[0] + 4), p(totalTop + 31));
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(11);
  doc.text(euro(total), p((COLS[3] + COLS[4]) / 2), p(totalTop + 24), { align: 'center' });

  // Fußtext
  doc.setFont('helvetica', 'normal');
  doc.setFontSize(7);
  const foot = [
    'Mit Ihrer Unterschrift bescheinigen Sie die Richtigkeit, der von Ihnen eingetragenen Abwesenheitszeiten von der Tätigkeitsstätte (Firmensitz). Bei falschen Angaben haften Sie für',
    'evtl. anfallende Steuernachzahlungen!! Nicht unterschriebene Abrechnungen gelten als nicht abgegeben!!',
    'Spesenabrechnungen müssen aus Abrechnungsgründen bis zum 1. Wochentag des Folgemonats abgegeben sein. Zu spät abgegebene Abrechnungen können',
    'nicht mehr berücksichtigt werden. AUSNAHME: Abwesenheit aus betrieblichen Gründen.',
  ];
  foot.forEach((t, i) => doc.text(t, p(75), p(707 + i * 18)));
  doc.setFontSize(10);
  doc.text('Unterschrift:', p(636), p(792));
  doc.setLineWidth(0.5);
  doc.line(p(722), p(796), p(988), p(796));
}

export async function buildPdf(input: PdfInput, jsPDFCtor?: typeof JsPDF): Promise<ArrayBuffer> {
  const Ctor = jsPDFCtor ?? (await import('jspdf')).jsPDF;
  const doc = new Ctor({ orientation: 'landscape', unit: 'pt', format: 'a4' });
  doc.setProperties({ title: `Spesenabrechnung ${monthLabel(input.from, input.to)}`, author: input.lastName });
  const summaries = summarizeDays(input.work).filter((d) => d.date >= input.from && d.date <= input.to);
  const days = new Map(summaries.map((d) => [d.date, d]));
  const weeks = weeksWithEntries(input.from, input.to, [...days.keys(), ...(input.vacationDates ?? [])]);
  weeks.forEach((week, i) => {
    if (i > 0) doc.addPage();
    drawPage(doc, input, week, days);
  });
  return doc.output('arraybuffer');
}
