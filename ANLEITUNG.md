# Slidekit – PowerPoint-Add-in für den Mac

Eigener Ribbon-Tab **„Slidekit“** mit:

| Gruppe | Buttons |
|---|---|
| Ausrichten | Links · Zentriert · Rechts · Oben · Mittig · Unten |
| Verteilen | Horizontal · Vertikal · **Tauschen** (2 Formen tauschen die Position) |
| Größe | Gleiche Breite · Gleiche Höhe · Beides (Vorbild ist die **zuerst** angeklickte Form) |
| Andocken | Horizontal (lückenlos nebeneinander) · Vertikal (lückenlos untereinander) |
| Seitenbereich | Sticker, Farben, Schriftgröße, Rechtschreibprüfung DE/EN, Textabstand, Standardfolien, Andock-Abstand (in cm) und allen Werkzeugen |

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
- **Textabstand:** Seitenbereich öffnen (Button **„Seitenbereich“**), Boxen markieren, oben im Feld den Wert in cm eintippen und Enter drücken, oder mit den Pfeilen ändern.
  Der Abstand gilt nur für die markierten Boxen, an allen vier Rändern. Das Feld zeigt den aktuellen Wert der markierten Box.
- **Gelber Sticker:** Im Seitenbereich klicken, die gelbe Textbox erscheint oben links auf der aktuellen Folie.
- **Farbe:** Füllung, Linie oder Schrift wählen, dann eine Farbe anklicken. Oben stehen die Designfarben der Präsentation, darunter die Standardfarben.
  Die Farben werden als fester Farbwert gesetzt und ändern sich nicht mit, wenn das Design gewechselt wird.
- **Schriftgröße:** A−/A+ oder Zahl eintippen und Enter. Ist nur ein Teil des Textes markiert, gilt es nur dafür.
- **Rechtschreibprüfung:** Boxen markieren, DE oder EN (US) klicken. PowerPoint prüft diese Boxen dann in der gewählten Sprache.
  Technisch wird die Folie dabei durch eine Kopie ersetzt. Links von anderen Folien auf diese Folie und Kommentare können dabei verloren gehen.
- **Standardfolien:** Den Seitenbereich öffnen (Button „Seitenbereich“), dann über **+ Datei** deine Vorlagen-.pptx wählen.
  Die Datei bleibt gespeichert. Klickst du auf eine Folie in der Liste, wird sie nach der aktuellen Folie eingefügt.
  Normalerweise übernimmt die Folie das Design der Präsentation. Mit dem Haken „Quellformatierung beibehalten“ behält sie ihr eigenes Design.

## Updates

Änderungen werden ins Repository gepusht. PowerPoint holt sich die neue Version beim nächsten Start.
Nur wenn sich `manifest.xml` ändert, die Terminal-Zeile oben noch einmal ausführen.

## Voraussetzung

Microsoft 365 / PowerPoint für Mac in einer aktuellen Version (ab 16.6x).
Benötigt wird PowerPoint-API 1.5 für das Lesen der Auswahl.
