# Arbeitszeit & Spesen

Web-App (PWA) für das iPhone zum Erfassen von Arbeitszeiten, Städten, Tankvorgängen und Spesen, mit Export als Excel-Datei.

## Funktionen

- Arbeitstag eintragen: Datum, Arbeitsbeginn, Arbeitsende, Pause, Städte, getankt ja/nein mit Litern, Notiz
- Urlaub: über „+“ → „Urlaub“ Anfang und Ende wählen, Montag bis Freitag werden als Urlaubstage eingetragen
- Stempeluhr: „Arbeitsbeginn jetzt“ und „Feierabend“
- Monatsansicht mit Arbeitszeit pro Tag und Monatssumme
- Spesen automatisch für Tage, an denen zwischen Arbeitsbeginn und Arbeitsende mindestens 8 Stunden liegen
  (Grenze und Betrag einstellbar, Betrag wird vor dem Export bestätigt)
- PDF-Spesenabrechnung im Layout der Firmenvorlage (eine Seite pro Woche, So–Sa), Nachname wird vor dem Export abgefragt
- Excel-Export (.xlsx): ein Blatt pro Monat, Spalte A Name und Infos, ab Spalte D ein Tag pro Spalte, am Ende Gesamt mit Arbeitszeit, Arbeitstagen und Bruttolohn (Stundenlohn × Stunden); Stundenlohn und Spesensatz stehen in Spalte A und
  kann in Excel nachträglich geändert werden
- Datensicherung als JSON-Datei
- Funktioniert offline, Daten liegen lokal im Gerät (IndexedDB)

## Auf dem iPhone installieren

Seite in Safari öffnen → Teilen → „Zum Home-Bildschirm“.

## Entwicklung

```bash
npm install
npm run dev      # Entwicklungsserver
npm test         # Tests
npm run build    # Produktions-Build nach dist/
```

## Aufbau

- `src/lib/types.ts` Datenmodell (mit `userId`, `updatedAt`, `deleted` für späteren Mehrbenutzer-Sync)
- `src/lib/repo.ts` einziger Datenzugriff; hier wird später der Server-Abgleich ergänzt
- `src/lib/calc.ts` Zeit- und Spesenberechnung
- `src/lib/export.ts` Excel-Export
- `src/components/` Oberfläche
- `public/sw.js` Offline-Cache
