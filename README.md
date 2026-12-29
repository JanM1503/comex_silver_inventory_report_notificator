# COMEX Silver Inventory Report Notificator

Sendet neue offizielle COMEX-Silberbestandsreports als ntfy-Push. Die
Meldungen enthalten Total, Eligible und Registered Silver, Aenderung
zum Vortag und aktuelle Menge in Feinunzen.

## Einrichtung

1. GitHub Actions aktivieren und das Repository-Secret `NTFY_TOPIC` auf
   den abonnierten ntfy.sh-Topic setzen (nur den Topic-Namen, keine URL).
2. Den Topic vertraulich halten. Dieses Repository ist oeffentlich und
   verwendet die bisherige ntfy.sh-Konfiguration ohne zusaetzliche Authentifizierung.
3. Workflow **Silver Alert** manuell starten; die Option `test_push`
   sendet eine ausdruecklich als TEST markierte Meldung.

## Betrieb

An Werktagen wird CME fix ab **21:05 Uhr Schweizer Zeit** abgefragt, dann jede
Minute bis 21:45 Uhr, bis der heutige Report da und gemeldet ist. Der Push
enthaelt die Zahlen und die Excel-Datei als Anhang (ntfy.sh loescht Anhaenge nach
einigen Stunden; der Knopf "Excel bei CME" oeffnet die jeweils aktuelle Datei).

GitHub Actions startet geplante Laeufe oft Stunden zu spaet. Darum gibt es viele
Startversuche; ein Lauf, der hoechstens 5 Stunden vor 21:05 Uhr beginnt, wartet
im Job bis zur genauen Zeit. Startet GitHub in diesen 5 Stunden keinen Lauf,
kommt die Meldung erst mit dem naechsten Lauf. Fuer garantierte Puenktlichkeit
kann ein externer Dienst den Workflow kurz vor 21:05 Uhr per `workflow_dispatch`
starten; er wartet dann ebenfalls.

Jeder Lauf fragt CME ausserdem sofort beim Start ab und holt verspaetete
Reports nach, auch nachts und am Wochenende. Ein Berichtsdatum wird nur einmal
gemeldet. In den Wochen, in denen nur die USA oder nur die Schweiz die Uhr
umgestellt hat, erscheint der Report meist gegen 20:05 Uhr; gemeldet wird er
trotzdem spaetestens um 21:05 Uhr, sofern ein Lauf wartet.

Der Workflow verwendet den aktuellen Stand von main und eine gemeinsame
Concurrency-Gruppe; der Zustand wird auch nach einem fehlgeschlagenen
Abruf oder Versand gespeichert. Pull Requests fuehren nur netzwerkfreie
Regressionstests aus. Normale Code-Pushes auf main fuehren Tests aus; ein
bewusst markierter Deployment-Commit mit `[ntfy-test]` sendet nach
erfolgreichen Regressionstests einen einmaligen Test-Push. State-Commits
loesen keinen Deployment-Test aus.

## Dauerhaftes Archiv

- `state/reports/YYYY-MM-DD.json`: erster beobachteter Report mit
  Originalzahlen (vorher/heute, Differenz, Prozent), Erkennungszeit in UTC,
  HTTP Last-Modified, Datei-SHA256 und Meldungstext.
- `delivery.status`: `pending` (noch nicht bestaetigt), `accepted`
  (ntfy hat eine ID zurueckgegeben) oder `legacy_cutoff` (Datum lag bei
  Einfuehrung des Archivs nicht nach dem alten Meldemarker; kein erneuter
  Versand und keine erfundene ID). Aenderungen derselben CME-Datei werden
  als Revision archiviert und nicht erneut gepusht.
- `state/last_report.txt`: hoechstes regulaer bestaetigtes Meldedatum
  (bestehender Wert bleibt erhalten).
- `state/observations.json`: bisherige Beobachtungen, weitergefuehrt
  ohne Einfluss auf den Zeitplan.
- `state/last_test_push.json`: letzter erfolgreicher TEST samt
  Bestandszahlen, ID und UTC-Annahmezeit; veraendert den regulaeren Marker nicht.

Die Meldungs-ID belegt die Annahme durch den ntfy-Server, nicht den Empfang
auf einem iPhone. Das Archiv enthaelt weder den Topic noch Zugangsdaten.
Ausstehende Nachrichten werden bei folgenden Laeufen, auch bei einem
CME-Ausfall, erneut versendet. Bereits bestaetigte Reports werden nicht
erneut versendet. Bei einem Prozessabbruch genau zwischen Serverannahme
und dem Git-Push oder einem unklaren Netzwerk-Timeout sind Duplikate
moeglich; die Zustellung ist nicht transaktional.

Historische Zahlen vor Einfuehrung des Archivs und Reports, die CME vor
dem ersten erfolgreichen Abruf bereits ersetzt hat, koennen nicht aus
der aktuellen Excel-Datei rekonstruiert werden. US-Feiertage koennen
ohne neue Berichte bleiben.

## Lokal

Python 3.12, Zeitzonendaten und Internet fuer Live-Abfragen vorausgesetzt.

```bash
python -m pip install xlrd==2.0.2 curl_cffi
python -m unittest discover -s tests -v
python silver_alert.py --file Silver_stocks.xls
```

Live-Aufrufe benoetigen `NTFY_TOPIC` und veraendern lokale State-Dateien.
Sie sollten nicht parallel zu GitHub Actions ausgefuehrt werden.
`--once` (auch Standard ohne Parameter) fragt CME sofort ab und bearbeitet
ausstehende Meldungen; `--wait` wartet bis 21:05 Uhr, `--poll` fragt danach
minuetlich ab; `--test-push` prueft den Versand
mit einer klar gekennzeichneten Testmeldung.
