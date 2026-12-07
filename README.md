# CompExcel - Java Excel Comparison Tool

Dieses Tool vergleicht zwei Excel-Dateien miteinander und erstellt einen übersichtlichen Excel-Bericht (`diff.xlsx`).

## 🚀 Features

* **Vergleich von Inhalten:** Vergleicht Zellen in gleichnamigen Tabellenblättern.
* **Farbige Unterschiede:** Geänderte Werte werden orange, nur in Datei 1 vorhandene Werte rot und nur in Datei 2 vorhandene Werte grün markiert.
* **Zusammenfassung:** Eine Übersicht zeigt die Anzahl der geänderten, entfernten und hinzugefügten Werte sowie fehlende Tabellenblätter.
* **Automatischer Export:** Generiert eine Ergebnisdatei (`diff.xlsx`) mit den Werten aus beiden Dateien direkt in den betroffenen Zellen.
* **Java-basiert:** Läuft plattformunabhängig (Windows, macOS, Linux).

## 🛠 Voraussetzungen

* **Java JDK 21** oder höher.
* **Apache POI Library** (5.5.1).
* Ein Build-Tool wie **Maven** oder **Gradle** (empfohlen).

## 📋 Installation & Vorbereitung

1. Klone das Repository:
   ```bash
   git clone https://github.com
   cd compexcel
   ```

2. Stelle sicher, dass die benötigten Abhängigkeiten (Apache POI) in deiner `pom.xml` oder `build.gradle` vorhanden sind.

## 💻 Verwendung

1. Lege die beiden zu vergleichenden Dateien als `datei1.xlsx` und `datei2.xlsx` in das Projektverzeichnis.
2. Starte das Programm über deine IDE oder die Konsole:
   
   Führe die Klasse `ExcelComparator` aus. Alternativ kannst du die Pfade als Argumente übergeben:
   ```bash
   java compexcel.ExcelComparator alte-datei.xlsx neue-datei.xlsx vergleich.xlsx
   ```

3. Ohne Argumente werden `datei1.xlsx`, `datei2.xlsx` und `diff.xlsx` im Projektverzeichnis verwendet. Mit zwei Argumenten lässt sich nur der Pfad der beiden Eingabedateien festlegen; die Ausgabe heißt dann weiterhin `diff.xlsx`.

## 📂 Projektstruktur

* `src/`: Quellcode des Java-Programms.
* `diff.xlsx`: Die generierte Datei mit den Unterschieden (nach Ausführung).

---
Erstellt von [brpwalter](https://github.com)
