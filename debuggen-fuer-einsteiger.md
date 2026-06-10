# Debuggen für Einsteiger — Server-Code in VS Code

Diese Anleitung ist für alle, die **bisher nur in den Edge Developer Tools** debuggt haben
und sich fragen: *„Wie debugge ich diese App?"* Wir gehen es ganz langsam und Klick für
Klick durch. Kein Vorwissen über Server-Debugging nötig.

> **Kurz vorweg — der wichtigste Satz der ganzen Anleitung:**
> Die Edge Developer Tools zeigen euch nur, was **im Browser** passiert. Unsere App macht
> das Wichtige aber **auf dem Server** (Anmeldung, Token, SharePoint-Aufrufe). Dafür braucht
> ihr einen **anderen** Debugger — den, der **in VS Code eingebaut** ist.

---

## Inhalt

1. [Erst verstehen: Wo läuft mein Code?](#1-wo-läuft-mein-code)
2. [Womit wir arbeiten: VS Code](#2-womit-wir-arbeiten-vs-code)
3. [Was ist ein Breakpoint? (ganz einfach)](#3-was-ist-ein-breakpoint)
4. [Einmalig einrichten: die `launch.json`](#4-einmalig-einrichten-die-launchjson)
5. [Euer erster Breakpoint — Klick für Klick](#5-euer-erster-breakpoint)
6. [Die Knöpfe der Debug-Leiste](#6-die-knöpfe-der-debug-leiste)
7. [Die Fenster links: Variables, Watch, Call Stack](#7-die-fenster-links)
8. [Werte ansehen: Hover und Debug Console](#8-werte-ansehen)
9. [Konkret in unserer App: zwei nützliche Breakpoints](#9-konkret-in-unserer-app)
10. [Logpoints — debuggen ganz ohne anzuhalten](#10-logpoints)
11. [Bedingte Breakpoints (nur anhalten, wenn …)](#11-bedingte-breakpoints)
12. [Bei Fehlern automatisch anhalten](#12-bei-fehlern-automatisch-anhalten)
13. [Wenn es nicht klappt — Troubleshooting](#13-troubleshooting)
14. [Und das Frontend? (Edge bleibt manchmal richtig)](#14-und-das-frontend)
15. [Spickzettel](#15-spickzettel)

---

## 1. Wo läuft mein Code?

Eure Anwendung besteht aus **zwei Hälften**, die an **zwei verschiedenen Orten** laufen:

```mermaid
flowchart LR
    subgraph Browser["🌐 Browser (auf dem PC des Benutzers)"]
      FE["Frontend: HTML, Buttons,<br/>Client-JavaScript"]
    end
    subgraph Server["🖥️ Node.js-Server (euer Express)"]
      BE["Backend: Login, Token,<br/>Graph-Aufrufe an SharePoint"]
    end
    FE -- "HTTP-Anfragen" --> BE
    BE -- "HTML / JSON zurück" --> FE

    EDGE["🔧 Edge DevTools<br/>schauen HIER rein"] -.-> Browser
    VSCODE["🐞 VS-Code-Debugger<br/>schaut HIER rein"] -.-> Server
```

| Was ihr debuggen wollt | Wo das läuft | Womit ihr debuggt |
|---|---|---|
| Button reagiert nicht, Layout kaputt, DOM | Browser (Frontend) | **Edge DevTools** (kennt ihr schon) |
| Login schlägt fehl, Token falsch, Graph-Aufruf | **Server (Backend)** | **VS-Code-Debugger** (neu für euch) |

**Bei dieser App passiert fast alles im Backend.** Die Anmeldung, das Holen des Tokens, die
Aufrufe `POST /sites/.../lists` — all das läuft im Node-Prozess auf dem Server, **nicht** im
Browser. Deshalb seht ihr davon in den Edge DevTools **nichts** und braucht den
VS-Code-Debugger.

> **Merksatz:** Edge DevTools = Lupe auf den Browser. VS-Code-Debugger = Lupe auf den Server.
> Es ist dasselbe Prinzip (anhalten, reinschauen) — nur an einem anderen Ort.

---

## 2. Womit wir arbeiten: VS Code

Wir nutzen **Visual Studio Code** (kurz **VS Code**) — den leichten, kostenlosen Editor, in
dem ihr euren Code ohnehin schreibt. Sein Debugger ist genau das Werkzeug, das die
Server-Seite eurer App sichtbar macht.

Das Beste daran: Der Debugger ist **bereits eingebaut**. Ihr braucht fürs Node-Debuggen
**keine** zusätzliche Erweiterung zu installieren. Falls ihr VS Code noch nicht habt:
[code.visualstudio.com](https://code.visualstudio.com/).

---

## 3. Was ist ein Breakpoint?

Ein **Breakpoint** (Haltepunkt) ist ein **Stopp-Schild**, das ihr in eine Code-Zeile setzt.
Wenn das Programm diese Zeile erreicht, **hält es dort an** und wartet. Solange es angehalten
ist, könnt ihr in Ruhe nachsehen:

- Welche Werte haben die Variablen **genau jetzt**?
- Stimmt das Token? Welche URL wird gerade aufgerufen? Was hat SharePoint geantwortet?

Das kennt ihr im Prinzip schon aus den Edge DevTools (Reiter **Sources** → links auf eine
Zeilennummer klicken). In VS Code ist es **dasselbe**, nur direkt im Editor, in dem ihr euren
Code schreibt — und es funktioniert für **Server-Code**.

---

## 4. Einmalig einrichten: die `launch.json`

Damit VS Code weiß, **wie** eure App im Debug-Modus gestartet wird, braucht es eine kleine
Konfigurationsdatei. Das macht ihr **einmal pro Projekt**.

**Schritt für Schritt:**

1. Öffnet in VS Code euren Projektordner (`File → Open Folder…`).
2. Klickt links in der Leiste auf das **„Run and Debug"**-Symbol (ein ▷ mit einem kleinen
   Käfer). Tastenkürzel: **`Strg`+`Umschalt`+`D`**.
3. Klickt auf **„create a launch.json file"**.
4. Wählt in der Liste **„Node.js"**.
5. VS Code legt die Datei `.vscode/launch.json` an. Ersetzt ihren Inhalt durch genau das hier:

```jsonc
{
  "version": "0.2.0",
  "configurations": [
    {
      "name": "Debug (tsx)",              // so heißt die Konfiguration in der Auswahl
      "type": "node",                     // wir debuggen einen Node.js-Prozess
      "request": "launch",                // VS Code STARTET die App selbst (wichtig!)
      "runtimeExecutable": "npx",
      "runtimeArgs": ["tsx", "src/server.ts"],  // startet euren Server über tsx
      "console": "integratedTerminal",    // Ausgaben landen im VS-Code-Terminal
      "envFile": "${workspaceFolder}/.env"      // lädt eure .env (CLIENT_ID usw.)
    }
  ]
}
```

Was die wichtigste Zeile bedeutet: **`"request": "launch"`** heißt *„VS Code soll die App
selbst starten und gleichzeitig den Debugger anhängen"*. Genau deshalb funktionieren eure
Breakpoints. (Das Gegenteil wäre `"attach"` — sich an einen schon laufenden Prozess hängen;
das ist für später.)

> **Wichtig:** Startet die App zum Debuggen **nicht** zusätzlich mit `npm run dev` im
> Terminal. Sonst läuft sie doppelt und der Port 3000 ist belegt. Zum Debuggen **nur** über
> die Taste `F5` starten (nächster Schritt).

---

## 5. Euer erster Breakpoint

Jetzt der eigentliche Ablauf — einmal komplett durchgespielt:

1. **Datei öffnen.** Öffnet z. B. die Datei mit dem Redirect-Handler
   (`src/routes/auth.ts`).
2. **Breakpoint setzen.** Fahrt mit der Maus **links neben eine Zeilennummer**. Dort
   erscheint ein **blassroter Punkt**. Klickt ihn an → er wird ein **kräftig roter Punkt**.
   Das ist euer Stopp-Schild. (Alternativ: Cursor in die Zeile, dann **`F9`** drücken.)
   Setzt ihn in die Zeile, in der das Token verarbeitet wird (z. B. direkt nach
   `acquireTokenByCode(...)`).
3. **Debugger starten.** Drückt **`F5`**. VS Code startet euren Server. Unten wird die
   Statusleiste **orange** — das Zeichen: „Debug-Modus läuft".
4. **Aktion auslösen.** Öffnet den Browser auf `http://localhost:3000` und klickt **„Sign
   in"**. Meldet euch an.
5. **VS Code hält an.** In dem Moment, in dem euer Server-Code die Breakpoint-Zeile erreicht,
   springt **VS Code in den Vordergrund**. Die Zeile ist jetzt **gelb hinterlegt** — hier
   steht das Programm gerade still. **Hier seid ihr „im Code drin".**
6. **Nachsehen.** Links seht ihr alle Variablen (nächste Kapitel). Fahrt mit der Maus über
   `result` oder `req.session` — der aktuelle Wert erscheint.
7. **Weiterlaufen lassen.** Drückt erneut **`F5`** („Continue") — das Programm läuft weiter,
   bis es den nächsten Breakpoint trifft (oder fertig ist).

Das war's. Genau dieser Ablauf — *Breakpoint setzen → `F5` → Aktion auslösen → anhalten →
nachsehen* — ist 95 % der täglichen Debug-Arbeit.

---

## 6. Die Knöpfe der Debug-Leiste

Sobald das Programm angehalten ist, erscheint oben eine kleine **Werkzeugleiste** mit
Knöpfen. Das sind die wichtigsten:

| Knopf | Taste | Was er tut | Alltags-Bild |
|---|---|---|---|
| **Continue** | `F5` | Weiterlaufen bis zum nächsten Breakpoint | „Fahr weiter bis zur nächsten Ampel" |
| **Step Over** | `F10` | Die aktuelle Zeile ausführen, dann auf der nächsten anhalten | „Einen Schritt weiter" |
| **Step Into** | `F11` | In die Funktion **hineinspringen**, die in dieser Zeile aufgerufen wird | „Schau, was da drin passiert" |
| **Step Out** | `Umschalt`+`F11` | Aus der aktuellen Funktion **herausspringen** | „Genug Details, zurück nach oben" |
| **Restart** | `Strg`+`Umschalt`+`F5` | App neu starten | „Nochmal von vorn" |
| **Stop** | `Umschalt`+`F5` | Debugging beenden | „Feierabend" |

Für den Anfang reichen **`F10`** (Schritt für Schritt durchgehen) und **`F5`** (weiterlaufen)
völlig aus. `F11`/`Step Into` braucht ihr, wenn ihr wissen wollt, was **innerhalb** einer
aufgerufenen Funktion passiert.

---

## 7. Die Fenster links

Während das Programm angehalten ist, zeigt die linke Spalte vier Bereiche:

- **VARIABLES** — alle Variablen, die **jetzt gerade** gültig sind, mit ihren Werten.
  Aufklappen per Pfeil (z. B. `req` → `session` → `accessToken`). **Das ist euer wichtigstes
  Fenster.**
- **WATCH** — hier tragt ihr **Ausdrücke ein, die ihr dauerhaft beobachten** wollt. Klickt
  auf das **`+`** und tippt z. B. `req.session.accessToken` oder `res.status`. Der Wert
  aktualisiert sich bei jedem Anhalten automatisch.
- **CALL STACK** — die **Aufrufkette**: „Welche Funktion hat welche aufgerufen, bis das
  Programm hier ankam?" Von oben (aktuell) nach unten (Start). Nützlich, um zu verstehen,
  *wie* der Code an diese Stelle geraten ist.
- **BREAKPOINTS** — eine **Liste aller Breakpoints**. Hier könnt ihr einzelne per Häkchen
  an-/ausschalten, ohne sie zu löschen.

---

## 8. Werte ansehen

Wenn das Programm angehalten ist, gibt es **drei Wege**, an einen Wert zu kommen:

1. **Hover (Maus drüberhalten).** Fahrt im Code über eine Variable — ein kleines Fenster
   zeigt ihren aktuellen Wert. Bei Objekten könnt ihr aufklappen.
2. **VARIABLES-Fenster.** Links durchklicken (siehe oben).
3. **Debug Console.** Öffnet sie mit **`Strg`+`Umschalt`+`Y`**. Dort könnt ihr **live
   Ausdrücke eintippen** und Enter drücken — als wäre es eine Mini-Kommandozeile mitten in
   eurem angehaltenen Programm. Beispiele:

   ```text
   req.session.accessToken          → zeigt das rohe Token
   req.session.account.username     → zeigt den angemeldeten Benutzer
   res.status                       → zeigt den HTTP-Status der Antwort
   ```

Das ist mächtiger als `console.log`, weil ihr **nichts in den Code schreiben** müsst und
**alles** abfragen könnt, was gerade gültig ist.

---

## 9. Konkret in unserer App

Zwei Breakpoints, die euch beim Bauen am meisten helfen:

### a) Nach dem Login — stimmt das Token?

Setzt einen Breakpoint im **Redirect-Handler** (`src/routes/auth.ts`), direkt **nach** dem
Token-Tausch. Meldet euch im Browser an. Wenn VS Code anhält:

- Schaut im VARIABLES-Fenster (oder per Hover) auf das Ergebnis von `acquireTokenByCode`.
- Kopiert den Wert von `accessToken` heraus und fügt ihn auf **https://jwt.ms** ein.
- Prüft die Claims: Steht unter `scp` z. B. `Sites.Manage.All`? Stimmt `upn`/`name`?

So seht ihr **sofort**, ob ein späterer 403-Fehler an einem **fehlenden Scope** (App-Seite)
oder an **fehlenden SharePoint-Rechten des Benutzers** liegt. (Das ist die Brücke zu Kap. 11
„Token-Inhalt prüfen" der Hauptanleitung.)

### b) Beim Graph-Aufruf — was geht raus, was kommt zurück?

Setzt einen Breakpoint in **`graphSend`** (`src/graph/sharePoint.ts`), in der Zeile **nach**
dem `fetch(...)`. Löst im Browser eine Aktion aus (z. B. „Liste anlegen"). Beim Anhalten:

- `path` und `method` → **welcher Aufruf** geht gerade an SharePoint?
- `res.status` → **200/201** (geklappt) oder **403/401** (Rechteproblem)?
- Tippt in die Debug Console `await res.text()`, um die **vollständige Fehlermeldung** von
  SharePoint zu lesen.

Damit klärt ihr die meisten „warum funktioniert mein CRUD nicht?"-Fragen in unter einer
Minute.

---

## 10. Logpoints

Ein **Logpoint** ist ein Breakpoint, der **nicht anhält**, sondern nur eine **Nachricht in
die Debug Console schreibt**. Das ist „print-Debugging", aber **ohne euren Code zu ändern**
(kein `console.log` einbauen und wieder entfernen).

**So geht's:** Rechtsklick **links neben die Zeilennummer** → **„Add Logpoint…"** → Text
eintippen. Variablen kommen in **geschweifte Klammern**:

```text
Aufruf {method} an {path} -> Status {res.status}
```

Statt anzuhalten, schreibt VS Code bei jedem Durchlauf genau diese Zeile mit den echten
Werten in die Console. Ein Logpoint wird als **rote Raute** (statt Punkt) angezeigt. Ideal,
um einen Ablauf zu beobachten, ohne ihn ständig zu unterbrechen.

---

## 11. Bedingte Breakpoints

Manchmal soll der Code **nur unter einer Bedingung** anhalten — z. B. nur beim **Löschen**,
nicht bei jedem Aufruf.

**So geht's:** Rechtsklick auf einen Breakpoint → **„Edit Breakpoint…"** → **Expression**
wählen → Bedingung eintippen, z. B.:

```text
method === 'DELETE'
```

Jetzt hält das Programm **nur** an, wenn diese Bedingung wahr ist. Praktisch, wenn eine Stelle
hundertmal durchlaufen wird, euch aber nur **ein bestimmter Fall** interessiert.

---

## 12. Bei Fehlern automatisch anhalten

VS Code kann **automatisch anhalten, sobald irgendwo ein Fehler (Exception) auftritt** — ihr
müsst nicht mal wissen, wo. Das ist Gold wert, wenn die App „einfach abstürzt".

**So geht's:** Im **BREAKPOINTS**-Fenster (unten links) gibt es zwei Häkchen:

- **Uncaught Exceptions** — anhalten bei Fehlern, die **nirgends abgefangen** werden (lasst
  das an).
- **Caught Exceptions** — anhalten **auch** bei Fehlern, die euer Code mit `try/catch`
  abfängt (zum gezielten Suchen nützlich, sonst eher aus).

Setzt ein Häkchen, löst den Fehler aus — VS Code hält **genau an der Zeile**, die den Fehler
wirft, und ihr seht im VARIABLES-Fenster, **warum**.

---

## 13. Troubleshooting

| Symptom | Wahrscheinliche Ursache | Lösung |
|---|---|---|
| Breakpoint ist **grau/hohl** statt rot („Unbound breakpoint") | App wurde **nicht** über den Debugger gestartet | Mit **`F5`** starten, nicht mit `npm run dev` im Terminal |
| Breakpoint wird **übersprungen** | Andere Konfiguration aktiv / falsche Datei | Oben links die Konfig **„Debug (tsx)"** wählen; richtige `.ts`-Datei? |
| **`Port 3000 already in use`** / `EADDRINUSE` | App läuft schon im Terminal **und** im Debugger | Das Terminal-`npm run dev` **stoppen** (`Strg`+`C`), dann `F5` |
| Beim Anhalten **falscher / fehlender Wert** | Variable ist in diesem Moment noch nicht gesetzt | Mit `F10` **eine Zeile weiter**, dann erneut schauen |
| Breakpoints in `.ts` halten nicht | Source Maps fehlen | `"sourceMap": true` im `tsconfig.json` (siehe Kap. 5 der Hauptanleitung) |
| Debugger startet, aber **`.env`-Werte fehlen** | `envFile` nicht gesetzt | Zeile `"envFile": "${workspaceFolder}/.env"` in der `launch.json` prüfen |

---

## 14. Und das Frontend?

Für **reines Browser-JavaScript** (ein Button reagiert nicht, das DOM stimmt nicht) sind die
**Edge DevTools weiterhin das richtige Werkzeug** — genau wie ihr es kennt (`F12` im Browser
→ Reiter **Sources** → Breakpoint setzen).

Bei dieser App ist das aber **selten** nötig, weil fast alles im Backend passiert. Erst wenn
ihr später viel interaktives Client-JavaScript schreibt, lohnt sich das. (VS Code kann
übrigens **auch** den Browser debuggen — über eine zweite Konfiguration vom Typ
`msedge` — aber das braucht ihr hier noch nicht.)

---

## 15. Spickzettel

| Aktion | Taste |
|---|---|
| Debugging starten / weiterlaufen (Continue) | `F5` |
| Breakpoint setzen/entfernen | `F9` |
| Eine Zeile weiter (Step Over) | `F10` |
| In Funktion hinein (Step Into) | `F11` |
| Aus Funktion heraus (Step Out) | `Umschalt`+`F11` |
| Debugging stoppen | `Umschalt`+`F5` |
| Neu starten | `Strg`+`Umschalt`+`F5` |
| „Run and Debug"-Ansicht | `Strg`+`Umschalt`+`D` |
| Debug Console | `Strg`+`Umschalt`+`Y` |

**Die drei Sätze, die ihr euch merken solltet:**

1. **Server-Code debuggt ihr in VS Code mit `F5`**, nicht in den Edge DevTools.
2. **Breakpoint setzen → `F5` → im Browser die Aktion auslösen → VS Code hält an → nachsehen.**
3. **Token-Probleme** an Breakpoint a) (jwt.ms), **Graph-Probleme** an Breakpoint b)
   (`res.status` + `res.text()`).
