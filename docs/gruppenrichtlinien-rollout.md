# Meetling für Outlook per Gruppenrichtlinie bereitstellen

Diese Anleitung richtet sich an die Windows-/Active-Directory-Administration.
Sie beschreibt die zentrale Vorgabe der Meetling-Installationsadresse und die
Verteilung des Outlook-Add-ins über Gruppenrichtlinien (GPO).

**Stand:** 5. Dezember 2026. Grundlage ist der MSI-Stand aus
[Commit f51e793](https://github.com/bavxhack/outlook_plugin_meetling/commit/f51e793671fe110f04f37556fe3fd33767c50228),
der mit Pull Request #9 nach `main` übernommen wurde. MSI-Installation,
Reparatur, COM-Aktivierung und gezielte Reaktivierung wurden für x86 und x64
unter einem Standardbenutzer in Windows-CI geprüft. Eine Verteilung in einer
Active-Directory-Domäne ist damit noch nicht abgenommen; dafür dient der unten
beschriebene Pilot.

## 1. Verteilungsmodell und Voraussetzungen

| Bestandteil | GPO-Bereich / Ausführung | Wirkung |
| --- | --- | --- |
| Meetling-MSI | **Benutzerkonfiguration**, Installation für den jeweiligen Benutzer | Dateien unter `%LOCALAPPDATA%`, COM-Registrierung unter `HKCU` |
| Verwaltete Serverkonfiguration | **Computerkonfiguration**, Dateien nach `%PROGRAMDATA%` kopieren | Dieselbe Installationsadresse für alle Benutzer dieses Computers |
| .NET Framework 4.8 und WebView2 Runtime | Vorab administrativ bereitstellen | Laufzeitvoraussetzungen |

Die aktuelle MSI ist **pro Benutzer** ausgelegt (`InstallScope="perUser"`).
Sie ist kein computerweites Paket. Deshalb die MSI der **Benutzerkonfiguration**
zuweisen. Eine Installation als SYSTEM, Computer-Startskript oder unter einem
anderen Administratorkonto registriert das Add-in nicht für die vorgesehenen
Benutzer. `ALLUSERS=1` macht aus diesem Paket keine computerweite Installation.

Voraussetzungen:

- Windows mit **Outlook Classic**; das neue Outlook unterstützt dieses COM-Add-in nicht.
- .NET Framework **4.8**; die MSI prüft diese Voraussetzung.
- Microsoft Edge **WebView2 Evergreen Runtime** für die Anmeldung. Die MSI
  enthält den Loader und die verwalteten WebView2-DLLs, aber nicht die Runtime.
  Siehe [Microsoft: WebView2 verteilen](https://learn.microsoft.com/microsoft-edge/webview2/concepts/distribution).
- Eine erreichbare Meetling-Installation über HTTPS mit gültiger Zertifikatskette.
- Leserechte auf die Paketfreigabe für die zugewiesenen Benutzer sowie auf die
  Konfigurationsquelle für die Zielcomputer.

### Outlook-Bitness bestimmt das Paket

| Outlook | MSI |
| --- | --- |
| 32 Bit, auch auf 64-Bit-Windows | `Meetling-OutlookAddIn-x86.msi` |
| 64 Bit | `Meetling-OutlookAddIn-x64.msi` |

Die Bitness steht in Outlook unter **Datei → Office-Konto → Info zu Outlook**.
Bei gemischten Installationen getrennte Zielgruppen/GPOs verwenden. Ein Benutzer
soll nicht beide MSI-Varianten erhalten. Insbesondere bei wechselnden
Arbeitsplätzen muss die Zuweisung zur dort vorhandenen Outlook-Bitness passen.

## 2. Installationsdateien vorbereiten

1. Bevorzugt die MSI-Dateien und Prüfsummen aus einem freigegebenen,
   [versionierten Release](https://github.com/bavxhack/outlook_plugin_meetling/releases)
   verwenden. Falls noch kein passendes Release veröffentlicht ist, im Repository
   unter [Actions → Outlook-Add-in erstellen](https://github.com/bavxhack/outlook_plugin_meetling/actions/workflows/build-outlook-addin.yml)
   einen erfolgreichen Lauf des freigegebenen Quellstands öffnen.
2. Die Artefakte **Meetling-OutlookAddIn-MSI-x64** bzw.
   **Meetling-OutlookAddIn-MSI-x86** herunterladen und entpacken.
   Jedes enthält die `.msi` und die zugehörige `.msi.sha256`.
3. Die SHA256-Prüfsumme der MSI mit der mitgelieferten Prüfsummendatei vergleichen:

   ```powershell
   Get-FileHash .\Meetling-OutlookAddIn-x64.msi -Algorithm SHA256
   Get-Content .\Meetling-OutlookAddIn-x64.msi.sha256
   ```

4. Die freigegebenen Dateien in eine **dauerhaft verfügbare, versionsbezogene
   UNC-Freigabe** kopieren. Bestehende Pakete nicht durch neue Builds ersetzen.

Beispielstruktur; `firma.example` und `fileserver` durch die eigenen Namen ersetzen:

```text
\\fileserver\Software\Meetling\
  1.3.7-build-f51e793\
    Meetling-OutlookAddIn-x64.msi
    Meetling-OutlookAddIn-x64.msi.sha256
    Meetling-OutlookAddIn-x86.msi
    Meetling-OutlookAddIn-x86.msi.sha256
  Configuration\
    config.json
```

Für die MSI-Freigabe benötigen die Zielbenutzer **Lesen/Ausführen**, die
Paketadministratoren Schreibrechte. Für `Configuration` müssen die Zielcomputer
lesen können, weil die Computer-GPO im Computerkontext zugreift. Freigabe- und
NTFS-Berechtigungen müssen beide passen. Normale Benutzer/Computer dürfen die
bereitgestellten MSI- und Konfigurationsdateien nicht verändern.

Actions-Artefakte sind zeitlich begrenzt verfügbar. Die GPO verwendet deshalb
die eigene UNC-Freigabe, keinen GitHub-Downloadlink und kein gemapptes Laufwerk.
Die neue Release-Pipeline veröffentlicht nach erfolgreichen Builds auf `main`
versionierte Releases mit MSI-Dateien und Prüfsummen. Bis diese Pipeline nach
`main` übernommen wurde und erstmals erfolgreich gelaufen ist, die geprüften
Actions-Artefakte verwenden. Für die GPO immer ein konkretes freigegebenes
Paket übernehmen, keinen veränderlichen „latest“-Downloadpfad verwenden.

## 3. Meetling-Server zentral vorgeben

Das Add-in liest die verwaltete Konfiguration aus:

```text
%PROGRAMDATA%\Meetling\OutlookAddIn\config.json
```

Diese Datei hat Vorrang vor der benutzereigenen Datei unter
`%LOCALAPPDATA%\Meetling\OutlookAddIn\config.json`. Bei vorhandener verwalteter
Konfiguration zeigt das Add-in die Vorgaben schreibgeschützt an. Die MSI erzeugt
oder überschreibt keine aktive `config.json`.

### Konfigurationsdatei erstellen

Folgenden Inhalt unter
`\\fileserver\Software\Meetling\Configuration\config.json` bereitstellen.
**`baseUrl` muss vor der Verteilung angepasst werden.** Die Beispieladresse ist
absichtlich nicht erreichbar.

```json
{
  "baseUrl": "https://meetling.example.invalid/",
  "apiBasePath": "api/v1/outlook/plugin/",
  "loginBasePath": "room/outlook/plugin/",
  "endpoints": {
    "login": "outlooklogin",
    "servers": "server",
    "createConference": "createConference",
    "logout": "logout"
  },
  "timeoutSeconds": 30
}
```

`baseUrl` ist die **Adresse der Meetling-Installation**, gegebenenfalls mit
Unterpfad, z. B. `https://konferenzen.firma.example/meetling/`. Nicht den API-
oder Login-Endpunkt in `baseUrl` eintragen. Im Beispiel mit Unterpfad ergibt sich:

```text
Anmeldung: https://konferenzen.firma.example/meetling/room/outlook/plugin/outlooklogin
Serverliste: https://konferenzen.firma.example/meetling/api/v1/outlook/plugin/server
```

Die übrigen Pfade bleiben relativ, ohne führenden `/`. Für `timeoutSeconds`
sind 1 bis 300 Sekunden zulässig. Keine Kommentare oder zusätzlichen,
unbekannten JSON-Felder hinzufügen. Als UTF-8 speichern.

Vorgegeben wird die Installationsadresse, nicht die Auswahl einer einzelnen
Konferenzserver-ID aus der API-Serverliste. Werden mehrere Konferenzserver
zurückgegeben, bleibt deren Auswahl Bestandteil des Add-in-Ablaufs.

### Computer-GPO für die Datei einrichten

1. In `gpmc.msc` eine GPO **Meetling – Serverkonfiguration** erstellen und mit
   der OU der **Zielcomputer** verknüpfen. Zunächst auf Pilotcomputer begrenzen.
2. Unter **Computerkonfiguration → Einstellungen → Windows-Einstellungen →
   Ordner** die Ordner `%ProgramData%\Meetling` und
   `%ProgramData%\Meetling\OutlookAddIn` mit Aktion **Aktualisieren** anlegen.
3. Für beide Ordner unter **Computerkonfiguration → Richtlinien →
   Windows-Einstellungen → Sicherheitseinstellungen → Dateisystem** passende
   NTFS-Rechte festlegen. Auch der übergeordnete Ordner muss gegen Ersetzen
   des Unterordners geschützt sein:

   | Identität | Berechtigung |
   | --- | --- |
   | SYSTEM | Vollzugriff |
   | Administratoren | Vollzugriff |
   | Benutzer | Lesen/Ausführen, keine Schreib- oder Löschrechte |

   Bestehende vererbte Schreibrechte entsprechend korrigieren. Die Einstellung
   betrifft **ProgramData**. Auch für eine bereits vorhandene `config.json`
   explizite Benutzer-Schreibrechte und Besitz prüfen; die Datei muss ebenfalls
   unter administrativer Kontrolle stehen. Der Benutzer benötigt weiterhin Schreibrechte in
   seinem eigenen `%LOCALAPPDATA%\Meetling\OutlookAddIn` für Einstellungen,
   Anmeldung und Logs.

4. Unter **Computerkonfiguration → Einstellungen → Windows-Einstellungen →
   Dateien** einen Eintrag mit folgenden Werten erstellen:

   | Feld | Wert |
   | --- | --- |
   | Aktion | **Aktualisieren** |
   | Quelldatei | `\\fileserver\Software\Meetling\Configuration\config.json` |
   | Zieldatei | `%ProgramData%\Meetling\OutlookAddIn\config.json` |
   | Nur einmal anwenden | **Nicht aktivieren**, damit Änderungen verteilt werden |

5. Die Computer-GPO anwenden lassen. Vor dem ersten Benutzer-Rollout prüfen,
   dass die Datei vorhanden, korrekt und für normale Benutzer lesbar ist.

Es gibt für die Serveradresse derzeit keine eigene ADMX-Vorlage oder
implementierte Registry-Richtlinie. Die Dateiverteilung ist der unterstützte
Weg; erfundene Registrywerte wie `Meetling\ServerUrl` werden nicht ausgewertet.

Eine vorhandene, aber ungültige oder unlesbare verwaltete Datei führt zu einer
Konfigurationsmeldung. Das Add-in fällt dann nicht auf eine möglicherweise
abweichende Benutzerkonfiguration zurück.

## 4. MSI mit einer Benutzer-GPO verteilen

1. In `gpmc.msc` eine zweite GPO erstellen, zum Beispiel
   **Meetling – Outlook x64 – Benutzer**.
2. Mit der OU der **Zielbenutzer** verknüpfen und zunächst einer Pilotgruppe
   zuweisen. Bei der Sicherheitsfilterung müssen sowohl die beabsichtigte
   Anwendung der GPO als auch ihre Lesbarkeit im Domänenkontext erhalten bleiben.
3. Unter **Benutzerkonfiguration → Richtlinien → Softwareeinstellungen →
   Softwareinstallation** **Neu → Paket** wählen.
4. Direkt den **vollständigen UNC-Pfad** öffnen, z. B.:

   ```text
   \\fileserver\Software\Meetling\1.3.7-build-f51e793\Meetling-OutlookAddIn-x64.msi
   ```

5. **Erweitert** wählen. Im Reiter **Bereitstellung** die Bereitstellungsart
   **Zugewiesen** und **Diese Anwendung bei der Anmeldung installieren**
   aktivieren. Nur eine Veröffentlichung/Anzeige zur optionalen Installation
   erfüllt den automatischen Rollout nicht.
6. Für 32-Bit-Outlook eine entsprechende x86-Zuweisung mit eigener Zielgruppe
   anlegen. Überschneidungen verhindern.
7. Outlook vollständig schließen. Für den Pilot GPOs aktualisieren und danach
   **abmelden und neu anmelden**. Ein bloßes `gpupdate` installiert eine
   bei Anmeldung zugewiesene Anwendung nicht zwingend sofort.

   ```powershell
   gpupdate /force
   gpresult /r /scope user
   ```

   Die wirksame Computer-GPO bei Bedarf zusätzlich in einer administrativen
   Konsole mit `gpresult /r /scope computer` prüfen.

8. Nach der Installation Outlook **als derselbe normale Benutzer** starten.
   Das Add-in sollte als **Meetling-Konferenzen** aktiv sein und das
   **Meetling**-Menüband anzeigen.

Bei noch nicht verfügbarem Netzwerk müssen zunächst die Domänen-/Freigabezugriffe
funktionieren. Je nach Domänenkonfiguration hilft die Richtlinie **Beim Neustart
des Computers und bei der Anmeldung immer auf das Netzwerk warten** unter
**Computerkonfiguration → Richtlinien → Administrative Vorlagen → System →
Anmelden**. Die Wirkung im Pilot prüfen.

Die MSI setzt `LoadBehavior=3` und entfernt frühere Deaktivierungseinträge nur,
wenn sie eindeutig Meetling zugeordnet werden können. Andere Add-ins und
unbekannte Einträge bleiben unverändert. Outlook muss geschlossen sein; im
stillen Rollout darf ein laufendes Outlook nicht durch gewaltsames Beenden
umgangen werden. Die Installation dann zum nächsten passenden Anmeldezeitpunkt
wiederholen.

### Stille Installation für einen Pilot-Test

Folgender Befehl dient zum Prüfen derselben MSI **im Kontext des Zielbenutzers**.
Die GPO-Softwareinstallation benötigt keinen zusätzlichen Anmeldeskript-Aufruf
von `msiexec`. Der Befehl ersetzt auch keine GPO-Zuweisung:

```powershell
$msi = '\\fileserver\Software\Meetling\1.3.7-build-f51e793\Meetling-OutlookAddIn-x64.msi'
$log = Join-Path $env:TEMP 'Meetling-MSI-Installation.log'
$arguments = @('/i', ('"{0}"' -f $msi), '/qn', '/norestart', '/L*V', ('"{0}"' -f $log))
$process = Start-Process "$env:WINDIR\System32\msiexec.exe" -ArgumentList $arguments -Wait -PassThru
$process.ExitCode
```

`0` bedeutet Erfolg, `3010` Erfolg mit erforderlichem Neustart. Bei `1618`
läuft bereits eine andere MSI-Installation; später erneut versuchen. `1625`
weist auf eine blockierende Installationsrichtlinie hin. Bei `1603` das
MSI-Protokoll auswerten. Ein wiederholter Aufruf derselben installierten MSI ist
keine vorgesehene Versionsprüfung für ein dauerhaftes Anmeldeskript.

## 5. Aktivierung und erste Anmeldung

Die Installation aktiviert Meetling für den nächsten Outlook-Start. Die
Anmeldung erfolgt weiterhin benutzerbezogen: Ohne gespeicherte Anmeldung kann
sich nach dem Outlook-Start das WebView2-Anmeldefenster öffnen. SSO/MFA richtet
sich nach der Meetling-Installation. Eine serverseitig erforderliche Anmeldung
wird durch die MSI oder GPO nicht ersetzt.

Keine Zugangsdaten, API-Tokens oder `plugin-token-*.bin` über GPO kopieren.
Tokens sind mit DPAPI an das jeweilige Benutzerkonto und die Installationsadresse
gebunden.

Falls die Organisation bereits die Office-Richtlinie **Liste verwalteter Add-Ins**
oder eine Sperre für nicht verwaltete Add-ins verwendet, muss dort die ProgID
**`Meetling.OutlookAddIn`** zugelassen sein. In der Office-16.0-Richtlinie liegt
die Liste unter:

```text
HKCU\Software\Policies\Microsoft\Office\16.0\Outlook\Resiliency\AddinList
```

Ein vorhandener **REG_SZ**-Wert namens `Meetling.OutlookAddIn` mit Inhalt `0`
sperrt das Add-in; `1` bedeutet immer aktiviert, `2` benutzerkonfigurierbar.
Die zuständige Administration entscheidet über diese Vorgabe. Bei verbindlicher
Aktivierung bevorzugt die vorhandenen Office-ADMX-Richtlinien verwenden, statt
mehrere konkurrierende GPOs für denselben Wert anzulegen. Die MSI überschreibt
keine Unternehmensrichtlinien und schaltet künftige Outlook-Absturzprüfungen
nicht pauschal aus.

## 6. Pilot prüfen und anschließend ausweiten

Vor Freigabe an alle Benutzer mindestens Folgendes unter einem normalen
Domänenkonto prüfen:

- Computer- und Benutzer-GPO werden laut `gpresult` tatsächlich angewendet.
- Die verwaltete Datei liegt unter ProgramData und enthält die richtige
  `baseUrl`; Benutzer können sie lesen, aber nicht ändern/ersetzen.
- **Windows-Einstellungen → Apps → Installierte Apps** enthält
  **Meetling Outlook Add-in** für den Pilotbenutzer.
- Im Benutzerprofil liegen die DLLs unter
  `%LOCALAPPDATA%\Meetling\OutlookAddIn\x64` bzw. `x86`.
- Outlook zeigt das aktive Add-in und das Meetling-Menüband.
- In **Meetling → Einstellungen** ist die administrierte Adresse
  schreibgeschützt vorgegeben.
- Anmeldung und **Neues Meetling** funktionieren, einschließlich Serverauswahl
  bei mehreren zurückgegebenen Servern.
- Ein weiterer Outlook-Start funktioniert ohne erneute manuelle Aktivierung.
- Bei mehreren Benutzern am selben Computer wird die MSI jedem vorgesehenen
  Benutzer separat zugewiesen. Nicht zugewiesene Konten erhalten keine
  COM-Registrierung aus der Installation eines anderen Kontos.

Nach erfolgreichem Pilot die Sicherheitsfilterung/Zielgruppen erweitern.

## 7. Änderungen, Updates und Entfernung

**Andere Meetling-Adresse:** Die JSON-Quelldatei aktualisieren. Nach der
Computer-GPO-Aktualisierung Outlook neu starten oder im Add-in
**Konfiguration neu laden** wählen. Für eine andere Installation kann eine
neue Anmeldung erforderlich sein; alte Tokens werden nicht für die neue
Adresse verwendet.

**MSI-Update:** Ein neues, geprüftes Paket in einer neuen Versionsfreigabe
ablegen, als neues GPO-Paket einrichten und im Reiter **Aktualisierungen** den
Vorgänger zuordnen. Den Upgrade-Weg zuerst im Pilot prüfen. Version und
Produktcode gehören zur MSI; die bisherigen Dateien auf der UNC-Freigabe
nicht einfach überschreiben. Auch unterschiedliche CI-Builds derselben
Produktversion können unterschiedliche Produktcodes haben. Alte Freigaben
für noch benötigte Reparatur-/Entfernungszugriffe verfügbar halten.

**Outlook-Bitnesswechsel:** Die bisherige MSI im bisherigen Benutzerkontext
entfernen und die neue passende Variante zuweisen. Nicht beide parallel
verteilen.

**Deinstallation:** In der GPO-Softwareinstallation das Paket entfernen und
bei gewünschter Entfernung die Option zur sofortigen Deinstallation für
Benutzer auswählen. Die tatsächliche Ausführung erfolgt bei der nächsten
geeigneten Richtlinienverarbeitung/Anmeldung. Alternativ kann die Administration
die MSI im jeweiligen Benutzerkontext mit `msiexec /x` entfernen. Einstellungen,
Tokens und Logs bleiben erhalten; die verwaltete Datei unter ProgramData wird
unabhängig von der MSI durch ihre eigene GPO verwaltet.

**Verwaltete Vorgabe aufheben:** Den GPP-Dateieintrag gezielt auf **Löschen**
umstellen und dessen Anwendung prüfen. Das bloße Entfernen einer
GPP-„Aktualisieren“-Einstellung löscht die bereits kopierte Datei nicht
automatisch. Nach Wegfall der Verwaltungsdatei kann wieder eine lokale
Benutzerkonfiguration greifen.

## 8. Fehlerdiagnose

| Symptom | Prüfung / nächster Schritt |
| --- | --- |
| MSI erscheint nicht beim Benutzer | Benutzer-OU, Sicherheitsfilter, angewendete GPO und UNC-Leserechte prüfen; danach neu anmelden. Nicht im SYSTEM-Profil nach der Benutzerinstallation suchen. |
| GPO-Installation scheitert | Ereignisanzeige **Microsoft → Windows → GroupPolicy → Operational** und **Windows-Protokolle → Anwendung**, Quelle **MsiInstaller**, prüfen. Pilotinstallation mit festem Logpfad aus Abschnitt 4 wiederholen. |
| MSI-Code 1625 | Installationsrichtlinie durch die zuständige Administration prüfen lassen. Die CI-Testskripte/-Richtlinien sind kein Domänen-Rolloutverfahren. |
| Installiert, aber Add-in nicht ladbar | Outlook-Bitness mit MSI abgleichen; Installation und Outlook müssen zum selben Benutzerkonto gehören. Ladeverhalten unter **COM-Add-Ins** prüfen. |
| Meetling bleibt deaktiviert | Office-Add-in-Richtlinien und **Deaktivierte Elemente** prüfen. Nicht eindeutig zuordenbare Einträge können eine einmalige gezielte Reaktivierung erfordern. Keine fremden Add-ins oder den gesamten `DisabledItems`-Schlüssel löschen. |
| Falscher Server / bearbeitbare Adresse | Existenz und Lesbarkeit von `%PROGRAMDATA%\Meetling\OutlookAddIn\config.json` sowie Computer-GPO prüfen; Outlook neu starten. |
| „Verwaltete Konfiguration ist ungültig oder nicht lesbar“ | JSON, HTTPS-Adresse, relative Pfade und Ordner-/Dateirechte prüfen. |
| Anmeldung öffnet nicht / WebView2-Fehler | WebView2 Evergreen Runtime und HTTPS-Erreichbarkeit des Login-Endpunkts prüfen. |

Das Add-in-Protokoll liegt unter:

```text
%LOCALAPPDATA%\Meetling\OutlookAddIn\diagnose.log
```

Bei einer Anfrage an den Support angeben: MSI-Datei/Build, Outlook-Bitness,
Windows-Version, angewendete GPOs, MSI-Exitcode sowie aktuelle relevante
Logeinträge. Keine Anmeldetokens oder Zugangsdaten mitsenden.

## Referenzen

- [Repository und Download-Workflow](https://github.com/bavxhack/outlook_plugin_meetling/actions/workflows/build-outlook-addin.yml)
- [Administrierte Konfiguration und API](https://github.com/bavxhack/outlook_plugin_meetling/blob/main/docs/plugin-api.md#administrierte-konfiguration)
- [JSON-Vorlage](https://github.com/bavxhack/outlook_plugin_meetling/blob/main/config.example.json)
- [MSI-Definition mit Installationsumfang und Aktivierung](https://github.com/bavxhack/outlook_plugin_meetling/blob/main/installer/Product.wxs)
- [Microsoft: Software per Gruppenrichtlinie bereitstellen](https://learn.microsoft.com/troubleshoot/windows-server/group-policy/use-group-policy-to-install-software)
