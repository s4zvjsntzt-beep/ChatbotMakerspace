# Leistungsrechner SGB II, UVG, Wohngeld, Kinderzuschlag

- `Leistungsrechner.xlsm`: Arbeitsmappe mit Schaltflächen und Makros
- `Leistungsrechner_ohne_Makros.xlsx`: gleiche Berechnung ohne Makros
- `quellen/`: `build.py` erzeugt beide Dateien, `test_rechner.py` vergleicht sie mit einer unabhängigen Referenzrechnung

Konzept, Vereinfachungen, offene Punkte und Quellen stehen im Blatt „Konzept“ der Arbeitsmappe.

Bauen: `python3 quellen/build.py` (benötigt xlsxwriter, openpyxl und LibreOffice). Änderungen direkt in Excel gehen beim nächsten Bauen verloren.
