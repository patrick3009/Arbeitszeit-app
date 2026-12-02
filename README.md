# Arbeitszeit & Spesen

Web-App (PWA) für das iPhone zum Erfassen von Arbeitszeiten, Städten, Tankvorgängen und Spesen, mit Export als Excel-Datei.

## Funktionen

- Arbeitstag eintragen: Datum, Arbeitsbeginn, Arbeitsende, Pause, Städte, getankt ja/nein mit Litern, Notiz
- Feiertage automatisch nach Bundesland (Einstellung unter „Mehr“ und beim Export), zählen nicht als Urlaub
- Urlaub: über „+“ → „Urlaub“ Anfang und Ende wählen, Montag bis Freitag werden als Urlaubstage eingetragen
- Stempeluhr: „Arbeitsbeginn jetzt“ und „Feierabend“
- Monatsansicht mit Arbeitszeit pro Tag und Monatssumme
- Spesen automatisch für Tage, an denen zwischen Arbeitsbeginn und Arbeitsende mindestens 8 Stunden liegen
  (Grenze und Betrag einstellbar, Betrag wird vor dem Export bestätigt)
- PDF-Spesenabrechnung im Layout der Firmenvorlage (eine Seite pro Woche, So–Sa), Nachname wird vor dem Export abgefragt
- Excel-Export (.xlsx): ein Blatt pro Monat, Zeile 1 Name und Monat, ab Zeile 4 jeder Tag eine Zeile (Leerzeile nach jeder Woche), darunter Gesamt und Zusammenfassung mit Arbeitszeit, Arbeitstagen, Urlaub genommen, Resturlaub, Stundenlohn und Bruttolohn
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
