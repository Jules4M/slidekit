# Slidekit – PowerPoint-Add-in für den Mac

Eigener Ribbon-Tab **„Slidekit“** mit:

| Gruppe | Buttons |
|---|---|
| Ausrichten | Links · Zentriert · Rechts · Oben · Mittig · Unten |
| Verteilen | Horizontal · Vertikal · **Tauschen** (2 Formen tauschen die Position) |
| Größe | Gleiche Breite · Gleiche Höhe · Beides (Vorbild ist die **zuerst** angeklickte Form) |
| Textabstand | Rand 0 · Standard · Einstellen… (alle Ränder oder links/rechts/oben/unten einzeln, in cm) |
| Andocken | Horizontal (lückenlos nebeneinander) · Vertikal (lückenlos untereinander) |
| Bibliothek | Seitenbereich mit Standardfolien, Andock-Abstand (in cm) und allen Werkzeugen |

---

## Installation in PowerPoint (Mac) – einmalig

1. PowerPoint beenden (⌘Q).
2. Das Programm **Terminal** öffnen (⌘ Leertaste, „Terminal“ eintippen) und diese Zeile einfügen und mit Enter bestätigen:

   ```
   mkdir -p ~/Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef && curl -fsSL https://jules4m.github.io/slidekit/manifest.xml -o ~/Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef/slidekit.xml && echo "Slidekit installiert"
   ```
3. PowerPoint starten und **Start → Add-ins** (bzw. **Einfügen → Add-ins → Meine Add-ins**) öffnen. Unter „Entwickler-Add-ins“ steht **Slidekit**, das einmal anklicken.
   Danach ist der Tab **Slidekit** im Menüband da.

Das Add-in selbst liegt unter https://jules4m.github.io/slidekit/ (GitHub Pages aus diesem Repository).

## Benutzung

- **Ausrichten und Größe:** mehrere Formen markieren (mit ⇧ klicken) und Button drücken.
  Bei *Größe* zuerst das Vorbild anklicken, dann die anderen.
- **Verteilen:** ab 3 Formen.
- **Tauschen:** genau 2 Formen markieren.
- **Andocken:** Die linke bzw. oberste Form bleibt stehen, die anderen rücken direkt daneben bzw. darunter.
  Den Abstand stellst du im Seitenbereich ein (Standard 0 cm).
- **Text-Innenabstand:** Textboxen oder Formen markieren.
  **Rand 0** setzt alle Ränder auf 0, **Standard** stellt den PowerPoint-Standard wieder her (links/rechts 0,25 cm, oben/unten 0,13 cm).
  **Einstellen…** öffnet den Seitenbereich: Bei „Alle Ränder“ einen Wert eintragen, oder links, rechts, oben und unten einzeln, dann **Übernehmen**.
  Leere Felder bleiben unverändert. **Aus Auswahl lesen** übernimmt die Werte einer markierten Box, so lässt sich ein Abstand auf andere Boxen übertragen.
- **Standardfolien:** Den Seitenbereich öffnen (Button „Folien & Einstellungen“), dann über **+ Datei** deine Vorlagen-.pptx wählen.
  Die Datei bleibt gespeichert. Klickst du auf eine Folie in der Liste, wird sie nach der aktuellen Folie eingefügt.
  Normalerweise übernimmt die Folie das Design der Präsentation. Mit dem Haken „Quellformatierung beibehalten“ behält sie ihr eigenes Design.

## Updates

Änderungen werden ins Repository gepusht. PowerPoint holt sich die neue Version beim nächsten Start.
Nur wenn sich `manifest.xml` ändert, die Terminal-Zeile oben noch einmal ausführen.

## Voraussetzung

Microsoft 365 / PowerPoint für Mac in einer aktuellen Version (ab 16.6x).
Benötigt wird PowerPoint-API 1.5 für das Lesen der Auswahl.
