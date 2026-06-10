"""
build-slides.py
===============
Reproduzierbarer Generator für slides.pptx.

Erzeugt aus dem hier eingebetteten Slide-Skript das Foliendeck zur Anleitung
"Azure-Web-App mit delegiertem SharePoint-Zugriff (TypeScript / Node.js)".
Inhaltlich parallel zu anleitung.md — bewusst sparsam (kein Branding, keine
Bilder), damit die Trainer:innen darüber schreiben können.

Voraussetzungen:
    pip install python-pptx

Aufruf:
    python build-slides.py
        -> erzeugt slides.pptx im selben Verzeichnis
    python build-slides.py --output slides.new.pptx
        -> erzeugt eine alternative Datei (nützlich, wenn slides.pptx in
           PowerPoint geöffnet und damit gesperrt ist)
"""

import argparse
import re
from pathlib import Path
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

# ---------------------------------------------------------------------------
# Slide-Definitionen
# ---------------------------------------------------------------------------
# Pro Folie ein Dict mit:
#   title   — Überschrift (bzw. Haupttitel bei Folie 1)
#   bullets — Body-Zeilen (oder Subtitle-Zeilen bei Folie 1).
#             Sub-Bullets beginnen mit 3 Leerzeichen ODER mit "→".
#   notes   — Speaker Notes für den Trainer (Stichpunkte).
#   table   — optional: {"columns": [...], "rows": [[...], ...]} für Referenz-Folien.
SLIDES = [
    # 1. Title-Slide
    {
        "title": "Azure-Web-App mit delegiertem SharePoint-Zugriff",
        "bullets": [
            "TypeScript · Node.js · Microsoft Graph",
            "Anmelden, SharePoint-Site wählen, Liste & Einträge bearbeiten",
            "Delegated Permissions — die App handelt im Namen des Benutzers",
            "Schritt für Schritt zum Selberbauen",
        ],
        "notes": [
            "Ziel der Einheit: eine eigene Web-App bauen, die sich an SharePoint-Daten setzt — anders als ein SPFx-Web-Part und anders als die app-only-Function mit Managed Identity.",
            "Roter Faden: Voraussetzungen (Werkzeuge + Azure) → Scaffolding → Code-Bausteine → lokal debuggen → deployen → in der Cloud debuggen.",
            "Wichtig: 'delegated' bedeutet, es sitzt ein angemeldeter Benutzer davor. Die App tut nur, was dieser Benutzer ohnehin in SharePoint darf.",
            "Diese Folien sind parallel zu anleitung.md — die .md ist die Mitmach-Unterlage mit allen Code-Snippets.",
        ],
    },

    # 2. Was wir bauen
    {
        "title": "Was wir bauen",
        "bullets": [
            "Server-seitige Web-App (Express) — kein reines Browser-Skript",
            "Confidential Client: hält ein Secret sicher auf dem Server",
            "Anmeldung per OAuth2 Auth-Code-Flow + PKCE (MSAL Node)",
            "Zugriff auf SharePoint über Microsoft Graph",
            "CRUD auf einer SP-Liste: anlegen, lesen, ändern, löschen",
        ],
        "notes": [
            "Server-seitig heißt: ein kleiner Express-Server wickelt Login ab, hält Tokens und ruft Graph auf. Der Browser zeigt nur die Oberfläche.",
            "Confidential Client = die App kann ein Geheimnis sicher aufbewahren (auf dem Server). Gegenteil: Public Client (SPA/Mobile), die das nicht kann.",
            "PKCE schützt den Auth-Code-Austausch zusätzlich — heute Standard, auch bei Confidential Clients.",
            "Wir greifen über Microsoft Graph zu, nicht über die SharePoint-REST-API direkt — ein Endpoint, ein Token-Modell, gut dokumentiert.",
        ],
    },

    # 2b. Lokal entwickeln, in Azure betreiben
    {
        "title": "Lokal entwickeln, in Azure betreiben",
        "bullets": [
            "Das Ziel ist Azure — aber man entwickelt und testet ZUERST lokal",
            "Entwicklung: euer Rechner · npm run dev · http://localhost:3000",
            "   → schneller Loop: Code ändern, sofort testen, Breakpoints — ohne Deploy",
            "Betrieb: Azure App Service · https://<app>.azurewebsites.net",
            "   → nach dem Deployment (Kap. 12) — dann läuft sie in der Cloud",
            "Eine Code-Basis — nur die Umgebungsvariablen wechseln",
            "App-Registration trägt BEIDE Redirect-URIs nebeneinander",
        ],
        "notes": [
            "Diese Folie beantwortet die Frage, die garantiert kommt: 'Warum lese ich überall localhost — soll die App nicht in Azure laufen?'",
            "Antwort: Doch, das Ziel ist Azure. localhost ist nur die Entwicklungsphase. Standard-Arbeitsweise: erst lokal bauen/testen, dann nach Azure deployen.",
            "Warum nicht gleich in Azure? Der lokale Loop ist viel schneller — Code ändern, Sekunden später testen, Breakpoints direkt in den .ts-Dateien. Bei jeder Änderung deployen wäre zäh.",
            "Deshalb stehen in der App-Registration SPÄTER beide Redirect-URIs nebeneinander: localhost (dev) und azurewebsites.net (prod). Kein Entweder-oder.",
            "Genau eine Code-Basis — lokal kommen die Werte aus .env, in Azure aus den App Settings. Sonst identisch.",
        ],
    },

    # 3. SPFx vs. Node-Web-App
    {
        "title": "SPFx-Web-Part vs. Node-Web-App",
        "bullets": [
            "Gleiche Aufgabe (Daten in einer SP-Liste), andere Stelle & andere Werkzeuge",
        ],
        "table": {
            "columns": ["Aspekt", "SPFx-Web-Part", "Node.js-Web-App"],
            "rows": [
                ["Wo läuft der Code", "SharePoint-Seite (Browser)", "Euer Server (App Service)"],
                ["Scaffolding", "yo @microsoft/sharepoint + gulp", "npm + tsc + Express"],
                ["Anmeldung / Token", "SPFx-Framework liefert", "ihr, mit MSAL Node"],
                ["App-Registration", "meist keine eigene", "eigene + Redirect + Secret"],
                ["Hosting", "SharePoint-App-Katalog", "eigener Webserver"],
            ],
        },
        "notes": [
            "Diese Folie holt die SPFx-Erfahrung der Teilnehmer ab — ihr kennt das eine, jetzt kommt das Pendant.",
            "Kernunterschied: SPFx nimmt euch Anmeldung, Token UND Hosting ab. Hier macht ihr diese drei Dinge selbst — dafür seid ihr nicht an die SharePoint-Seite gebunden.",
            "Beim Scaffolding ist der größte Bruch: kein Yeoman-Generator und kein gulp. Stattdessen die normale Node-Werkzeugkette (Folie 'Scaffolding').",
            "App-Registration: Bei SPFx nutzt man oft den geteilten SharePoint-Online-Client-Service-Principal. Hier braucht ihr eine eigene App-Reg mit Redirect-URI und Secret.",
        ],
    },

    # 4. Delegated vs. Application
    {
        "title": "Delegated vs. Application — warum delegated?",
        "bullets": [
            "Delegated: App handelt im Namen des angemeldeten Benutzers",
            "   → Token trägt Benutzer-Claims · SharePoint filtert nach SEINEN Rechten",
            "Application (app-only): App handelt als sie selbst, kein Benutzer",
            "   → für Hintergrund-Jobs (Function + Managed Identity)",
            "Faustregel: Sitzt ein Mensch davor und klickt? → delegated",
        ],
        "notes": [
            "Das ist die wichtigste Auth-Entscheidung. Verwechslung führt zu unsicheren oder unbenutzbaren Apps.",
            "Delegated: doppelte Hürde — die App muss den Scope haben UND der Benutzer muss auf der Site berechtigt sein. Ein Leser kann mit dieser App nichts löschen.",
            "Application/app-only ist das app-only-Beispiel der Schwester-Unterlage (Azure Function + Managed Identity). Dort gibt es keinen Benutzer, der klickt.",
            "Unser Use-Case (Mensch wählt Site, bearbeitet Einträge) ist klar delegated.",
        ],
    },

    # 5. Architektur — Auth-Code-Flow
    {
        "title": "Architektur — der Auth-Code-Flow",
        "bullets": [
            "1. Browser → /auth/signin",
            "2. App → Entra: Auth-Code-URL (Scopes + PKCE-Challenge)",
            "3. Benutzer meldet sich an + Consent",
            "4. Entra → /auth/redirect mit Code",
            "5. App tauscht Code + PKCE-Verifier gegen Access-Token",
            "6. App ruft Graph mit Bearer-Token → SharePoint",
            "Browser sieht nie das Secret — nur eine Session-Cookie",
        ],
        "notes": [
            "Den Ablauf am besten an der Tafel nachzeichnen: Browser ↔ App ↔ Entra ↔ Graph ↔ SharePoint.",
            "PKCE: Die App erzeugt vor dem Login ein Verifier/Challenge-Paar. Die Challenge geht mit zur Login-Seite, der Verifier bleibt in der Session und beweist beim Code-Tausch, dass derselbe Client den Flow gestartet hat.",
            "responseMode form_post: Entra schickt den Code per HTTP-POST an /auth/redirect — sicherer als per URL-Query. Deshalb braucht der Server express.urlencoded().",
            "Pointe: Das Client Secret lebt nur im Server-Prozess. Der Browser hält nur die Session-Cookie.",
        ],
    },

    # 6. Voraussetzung A — Werkzeuge
    {
        "title": "Voraussetzung A — Werkzeuge auf dem Rechner",
        "bullets": [
            "Node.js LTS (≥ 20) + npm — die Laufzeit",
            "VS Code — Editor + Debugger",
            "Azure CLI (az) — App-Registration + Deployment per Kommandozeile",
            "Git — Versionierung + Deploy-Optionen",
            "Azure-Abo + Microsoft-365-Tenant (mit SharePoint Online)",
            "Rollen: Application Developer (App-Reg) · Global Admin (Consent)",
        ],
        "notes": [
            "node -v / npm -v / az version zum Prüfen — vor dem Workshop sicherstellen, dass alles installiert ist.",
            "Optionale VS-Code-Extensions: 'Azure App Service' (Deploy per Rechtsklick) und 'Azure Resources'.",
            "Rollen-Hinweis ist wichtig: Ohne Global Admin (oder Privileged Role Administrator) lässt sich der Admin-Consent für Sites.* nicht erteilen — vorher klären, wer das im Tenant kann.",
        ],
    },

    # 7. Voraussetzung B — App-Registration
    {
        "title": "Voraussetzung B — App-Registration anlegen",
        "bullets": [
            "Entra ID → App registrations → New registration",
            "Plattform Web — NICHT 'Single-page application'",
            "   → Web = Confidential Client mit Secret · SPA hätte keins",
            "Redirect-URI: http://localhost:3000/auth/redirect",
            "Notieren: Application (client) ID + Directory (tenant) ID",
        ],
        "notes": [
            "Häufigster Anfängerfehler: Plattform 'SPA' wählen. Dann verweigert Entra später den Client-Credentials-/Secret-Teil. Für eine server-seitige App ist es IMMER 'Web'.",
            "localhost ist die einzige Ausnahme, für die Entra einen Redirect ohne HTTPS erlaubt — gut fürs lokale Entwickeln.",
            "Single-Tenant (AzureADMyOrg) genügt, solange nur euer eigener Tenant die App nutzt. Multi-Tenant nur, wenn fremde Tenants sich anmelden sollen.",
            "Client-ID und Tenant-ID landen später in der .env bzw. den App Settings.",
        ],
    },

    # 8. Voraussetzung B — Secret + Permissions
    {
        "title": "Voraussetzung B — Secret & Berechtigungen",
        "bullets": [
            "Certificates & secrets → New client secret → Value SOFORT kopieren",
            "API permissions → Microsoft Graph → Delegated:",
            "   → User.Read (User-Consent) — Anmeldung + Profil",
            "   → Sites.Read.All (Admin-Consent) — Sites suchen / lesen",
            "   → Sites.Manage.All (Admin-Consent) — Liste anlegen + Item-CRUD",
            "„Grant admin consent for <Tenant>“ nicht vergessen",
        ],
        "notes": [
            "Der Secret-Value wird nur EINMAL angezeigt — sofort kopieren. Nicht die Secret-ID verwechseln (die braucht man nicht).",
            "Warum diese drei: User.Read fürs Anmelden; Sites.Read.All fürs Suchen/Auswählen der Site; Sites.Manage.All fürs Anlegen von Listen UND das Schreiben von Einträgen.",
            "Sites.Manage.All ist die mächtigste der drei und deckt Sites.ReadWrite.All (Item-CRUD) bereits ab. Wer keine Listen anlegt, kommt mit Sites.ReadWrite.All aus.",
            "Ohne Admin-Consent kommt beim ersten Sites.*-Aufruf AADSTS65001. Klären, wer den Consent erteilt.",
            "Produktions-Hinweis: lieber Zertifikat statt Secret, und das in Key Vault — kommt auf der Sicherheits-Folie.",
        ],
    },

    # 9. Scaffolding — Werkzeuge statt Yeoman/gulp
    {
        "title": "Scaffolding — die Werkzeuge (statt Yeoman + gulp)",
        "bullets": [
            "Kein Yeoman-Generator, kein gulp — die normale Node-Werkzeugkette",
        ],
        "table": {
            "columns": ["Werkzeug", "Rolle", "SPFx-Pendant"],
            "rows": [
                ["npm init", "Projekt + package.json", "yo @microsoft/sharepoint"],
                ["TypeScript (tsc)", "Typen + Kompilieren", "(in SPFx schon dabei)"],
                ["tsx", "TS ausführen + Watch im Dev", "gulp serve"],
                ["Express", "der Webserver", "SharePoint-Seite hostet sonst"],
                ["@azure/msal-node", "Anmeldung + Tokens", "AadHttpClient / MSGraphClient"],
            ],
        },
        "notes": [
            "Genau diese Folie beantwortet die Frage 'welche Tools nehme ich zum Scaffolding'. Antwort: das Standard-Node-Werkzeug, kein SharePoint-spezifischer Generator.",
            "tsx ist der moderne, schnelle Weg, TypeScript ohne separaten Build-Schritt auszuführen (inkl. Watch). Alternative: ts-node.",
            "Express ist die naheliegende Wahl; Fastify ginge genauso. KISS: Express, weil das offizielle MSAL-Node-Tutorial darauf aufbaut.",
            "@azure/msal-node ist das Pendant zu dem, was bei SPFx das Framework still erledigt: Tokens holen und cachen.",
        ],
    },

    # 10. Scaffolding — Befehle
    {
        "title": "Scaffolding — die Befehle",
        "bullets": [
            "Variante 1 — manuell (durchsichtig, empfohlen zum Lernen):",
            "   → npm init -y",
            "   → npm i express express-session @azure/msal-node dotenv",
            "   → npm i -D typescript tsx @types/node @types/express @types/express-session",
            "   → npx tsc --init   (dann outDir/rootDir/sourceMap setzen)",
            "Variante 2: npx express-generator-typescript <name>",
            "Variante 3: Sample Azure-Samples/ms-identity-node als Vorlage",
        ],
        "notes": [
            "Variante 1 zeigt jeden Baustein — das ist die transferierbare Kompetenz. Variante 2/3 sind schneller, aber mit mehr Vorgegebenem.",
            "package.json-Skripte: dev = 'tsx watch src/server.ts', build = 'tsc', start = 'node dist/server.js'.",
            "sourceMap: true im tsconfig ist wichtig fürs Debuggen (Breakpoints in .ts).",
            "Das offizielle Sample ms-identity-node ist JavaScript — gut zum Abgucken der Auth-Logik, der SharePoint-CRUD-Teil kommt von euch.",
        ],
    },

    # 11. Projektstruktur
    {
        "title": "Projektstruktur",
        "bullets": [
            "src/server.ts — Express-Setup, Session, Routen-Registrierung",
            "src/authConfig.ts — MSAL-Config aus Umgebungsvariablen",
            "src/auth/authProvider.ts — Login, Redirect-Handler, Token holen",
            "src/graph/sharePoint.ts — Graph-Aufrufe: Sites, Listen, Einträge",
            "src/routes/ — auth.ts (Anmeldung) + app.ts (Startseite + CRUD)",
            "src/views/render.ts — Minimal-Oberfläche (server-side HTML)",
            ".env (NICHT committen!) · .gitignore: node_modules, dist, .env",
        ],
        "notes": [
            "Schlankes, nachvollziehbares Layout — keine Framework-Magie. Jede Datei hat eine klare Aufgabe.",
            "Trennung auth/ (Identität) und graph/ (Daten) hält den Kopf frei: erst Token besorgen, dann damit arbeiten.",
            "views/render.ts ist die Oberfläche — bewusst simples server-side HTML, kein Framework. Erst damit wird die App klickbar (anmelden, Site wählen, CRUD).",
            "Wichtig: .env gehört in .gitignore. Geheimnisse nie ins Repo.",
        ],
    },

    # 12. Konfiguration
    {
        "title": "Konfiguration — Geheimnisse aus der Umgebung",
        "bullets": [
            "Nichts hartkodieren — alles über Umgebungsvariablen",
            "Lokal: .env (mit dotenv geladen)",
            "In Azure: App Settings (siehe Deployment-Folie)",
            "Scopes pro Bedarf trennen (incremental consent):",
            "   → Login: ['User.Read']  ·  Schreiben: ['Sites.Manage.All']",
        ],
        "notes": [
            "Dieselbe Code-Basis läuft lokal und in der Cloud — nur die Quelle der Variablen wechselt (.env vs. App Settings). Kein Code-Diff zwischen DEV und PROD.",
            "Incremental Consent: erst beim Login nur User.Read anfragen, die größeren Sites-Scopes erst, wenn der Benutzer wirklich schreibt. Kleinerer erster Consent-Dialog.",
            "In der .env stehen CLIENT_ID, TENANT_ID, CLIENT_SECRET, REDIRECT_URI, SESSION_SECRET, GRAPH_API_ENDPOINT.",
        ],
    },

    # 13. Authentifizierung
    {
        "title": "Authentifizierung mit MSAL Node",
        "bullets": [
            "ConfidentialClientApplication aus @azure/msal-node",
            "Auth-Code-Flow mit PKCE:",
            "   → /signin: PKCE erzeugen, zur Entra-Login-Seite leiten",
            "   → /redirect (form_post): Code + Verifier → Access-Token",
            "Token + Account in die Session legen",
            "Mehr Scopes später: acquireTokenSilent({ account, scopes })",
        ],
        "notes": [
            "MSAL kapselt das OAuth2-Plumbing: getAuthCodeUrl(), acquireTokenByCode(), acquireTokenSilent(). Ihr ruft drei Methoden auf, MSAL macht den Rest.",
            "CryptoProvider.generatePkceCodes() liefert Verifier + Challenge. Verifier in der Session merken, Challenge mit zur Login-URL.",
            "form_post: Entra schickt den Code per POST → Route ist app.post('/auth/redirect', ...) und braucht express.urlencoded({ extended: true }).",
            "acquireTokenSilent holt das Token aus dem Cache oder per Refresh-Token. Bei InteractionRequiredAuthError den Benutzer erneut durch /signin schicken (mit größeren Scopes).",
        ],
    },

    # 14. Site auswählen
    {
        "title": "Site auswählen (Microsoft Graph)",
        "bullets": [
            "Benutzer wählt die Ziel-Site, in der die Daten liegen",
            "GET /sites?search={query}   (Scope Sites.Read.All)",
            "site-id ist zusammengesetzt: {hostname},{siteCollectionId},{webId}",
            "Alternativ direkt: GET /sites/{hostname}:/sites/{pfad}",
            "Gewählte site-id in der Session (oder persistent) merken",
        ],
        "notes": [
            "Der Use-Case verlangt 'Site auswählen' — also Graph nach Sites suchen lassen und den Treffer anbieten.",
            "Die zusammengesetzte site-id ist genau der Wert, der in allen folgenden Listen-/Item-Aufrufen als {site-id} verwendet wird. Nicht selbst zusammenbauen — den Wert aus der Suchantwort nehmen.",
            "Wer die Site-URL schon kennt, kann den :/sites/<pfad>:-Weg nehmen und spart die Suche.",
            "Soll die App sich die Site dauerhaft merken (über die Session hinaus), die site-id persistent ablegen.",
        ],
    },

    # 15. Liste & Einträge — CRUD
    {
        "title": "Liste & Einträge — das CRUD",
        "bullets": [
            "Alles über Microsoft Graph · die Berechtigung hängt an der Operation · least privilege",
        ],
        "table": {
            "columns": ["Operation", "Graph-Endpoint", "Delegated Permission"],
            "rows": [
                ["Liste anlegen", "POST /sites/{id}/lists", "Sites.Manage.All"],
                ["Listen lesen", "GET /sites/{id}/lists", "Sites.Read.All"],
                ["Eintrag anlegen", "POST .../lists/{id}/items", "Sites.ReadWrite.All"],
                ["Einträge lesen", "GET .../items?expand=fields", "Sites.Read.All"],
                ["Eintrag bearbeiten", "PATCH .../items/{id}/fields", "Sites.ReadWrite.All"],
                ["Eintrag löschen", "DELETE .../items/{id}", "Sites.ReadWrite.All"],
            ],
        },
        "notes": [
            "Diese Tabelle ist das Herz des Use-Cases — Liste anlegen, Einträge anlegen/bearbeiten/löschen.",
            "Der wichtigste Merksatz: Eine LISTE anzulegen braucht Sites.Manage.All, ein EINTRAG braucht nur Sites.ReadWrite.All. Genau hier vertun sich viele.",
            "Bearbeiten geht auf .../items/{id}/fields (PATCH der Felder), nicht auf das Item selbst. Löschen geht auf das Item (DELETE, liefert 204 ohne Body).",
            "Wir zeigen rohe REST-Aufrufe (fetch), damit Endpoint und Berechtigung sichtbar bleiben. Wer mag, nimmt @microsoft/microsoft-graph-client mit Typen.",
        ],
    },

    # 16. Lokal starten & debuggen
    {
        "title": "Lokal starten & debuggen",
        "bullets": [
            "npm run dev → tsx watch → http://localhost:3000",
            "localhost ist die einzige HTTP-Ausnahme für Redirect-URIs",
            "VS Code launch.json: type node, runtimeExecutable npx, args [tsx, src/server.ts]",
            "sourceMap: true → Breakpoints direkt in den .ts-Dateien",
            "Access-Token auf jwt.ms prüfen: scp (Scopes) + upn (Benutzer)",
            "Definition of Done: anmelden → Site wählen → Liste + Eintrag anlegen/ändern/löschen",
        ],
        "notes": [
            "Erinnerung an die Folie 'Lokal entwickeln, in Azure betreiben': Das hier ist die ENTWICKLUNGSPHASE auf eurem Rechner. Der Azure-Betrieb kommt zwei Folien später (Deployment).",
            "tsx watch startet den Server neu, sobald sich Code ändert — wie 'gulp serve' bei SPFx.",
            "Breakpoints am besten in /auth/redirect (Token-Tausch) und in der Graph-Sende-Funktion (Antwort sehen).",
            "jwt.ms ist das Diagnose-Werkzeug Nr. 1: Steht der erwartete Scope im scp-Claim? Ist der richtige Benutzer (upn) drin? So trennt man 'Scope fehlt' von 'Benutzer hat kein SP-Recht'.",
            "envFile in der launch.json lädt die .env in den Debug-Prozess.",
        ],
    },

    # 17. Deployment
    {
        "title": "Deployment nach Azure App Service",
        "bullets": [
            "Ziel: Azure App Service (Linux, Node 20)",
            "Weg A: az webapp up --runtime NODE:20-lts --sku B1 --location westeurope",
            "Weg B: VS Code → Rechtsklick → 'Deploy to Web App'",
            "Weg C: azd up (Infrastruktur + Code in einem Rutsch)",
            "Optional: Oryx baut in der Cloud (SCM_DO_BUILD_DURING_DEPLOYMENT=true)",
        ],
        "notes": [
            "az webapp up ist der schnellste Einstieg: erzeugt Resource Group, Plan und Web-App und lädt den Code hoch.",
            "Vorher 'npm run build', wenn ihr lokal kompiliert. Oder Oryx in der Cloud bauen lassen (npm install + npm run build).",
            "Startkommando bei kompiliertem TS: node dist/server.js (App Service → Configuration → Startup Command), falls Oryx es nicht selbst errät.",
            "azd ist die Wahl, wenn Infrastruktur als Code mitgeliefert werden soll (Bicep-Templates im Repo).",
        ],
    },

    # 18. Nach dem Deploy — Pflichtschritte
    {
        "title": "Nach dem Deploy — drei Pflichtschritte",
        "bullets": [
            "1. App Settings setzen — die .env-Werte gehören nach Azure, nicht ins Repo",
            "2. Produktiv-Redirect-URI in der App-Registration ergänzen:",
            "   → https://<app>.azurewebsites.net/auth/redirect",
            "3. Cookie secure: true  +  app.set('trust proxy', 1)",
            "Sonst: Login-Schleife oder leere Session in der Cloud",
        ],
        "notes": [
            "Das sind die drei Dinge, die nach dem ersten Cloud-Deploy fast immer fehlen.",
            "App Settings: CLIENT_ID, TENANT_ID, CLIENT_SECRET, REDIRECT_URI (jetzt die HTTPS-Prod-URL!), POST_LOGOUT_REDIRECT_URI, GRAPH_API_ENDPOINT, SESSION_SECRET.",
            "Die Prod-Redirect-URI muss ZUSÄTZLICH zur localhost-URI in der App-Reg stehen — beide gleichzeitig, exakt geschrieben.",
            "Hinter dem App-Service-Proxy braucht es trust proxy + secure Cookie, sonst wird die Session-Cookie verworfen und der Login dreht sich im Kreis.",
        ],
    },

    # 19. In der Cloud debuggen
    {
        "title": "In der Cloud debuggen",
        "bullets": [
            "Log stream: az webapp log tail --name <app> --resource-group <rg>",
            "Logging erst aktivieren: az webapp log config --application-logging filesystem",
            "Application Insights: Requests, Fehler, Exceptions — dauerhaft, per KQL abfragbar",
            "SSH/Console im Portal: env + Dateien im Container prüfen",
            "Häufigste Ursachen: Redirect-Mismatch oder fehlende App Setting",
        ],
        "notes": [
            "Log stream ist live und flüchtig — Seite aufrufen, Fehler in Echtzeit mitlesen. Gut für Startfehler und console.log.",
            "Application Insights speichert dieselben Daten dauerhaft und macht sie abfragbar (KQL) — für 'warum ist der Aufruf vor 10 Minuten gescheitert?'.",
            "Typischer Ablauf 'lokal geht's, Cloud nicht': Log stream offen, Seite laden, meist Redirect-URI-Mismatch (Prod-URI fehlt) oder fehlendes CLIENT_SECRET/SESSION_SECRET.",
            "SSH-Konsole: 'env | grep CLIENT' zeigt schnell, ob die App Settings wirklich angekommen sind.",
        ],
    },

    # 20. Sicherheit & Least Privilege
    {
        "title": "Sicherheit & Least Privilege",
        "bullets": [
            "Secret nie ins Repo — .env lokal, App Settings in Azure",
            "Produktion: Zertifikat + Key Vault + Managed Identity zum Lesen",
            "Least Privilege bei Scopes: kein Manage, wenn ReadWrite reicht",
            "Sites.Selected als Härtung statt tenant-weiter *.All-Rechte",
            "HTTPS erzwingen, sichere Cookies, langes SESSION_SECRET",
        ],
        "notes": [
            "Das Secret im Klartext (Datei/App Setting) ist nur für den Einstieg okay. Sauber: Zertifikat statt Secret, gelagert in Key Vault, von der App per Managed Identity gelesen — dann gibt es nichts zu rotieren oder zu verlieren.",
            "Least Privilege: Nur die Scopes anfordern, die das jeweilige Feature wirklich braucht (incremental consent).",
            "Sites.Selected schaltet den Zugriff PRO Site frei statt tenant-weit — mehr Einrichtung (ein Grant je Site), aber das saubere Modell für Produktion. Für den ersten Bau genügt der *.All-Weg.",
            "Hinter dem Proxy: secure + httpOnly + sameSite für die Session-Cookie. Im Token-Cache liegen Zugangstokens — das SESSION_SECRET schützt sie.",
        ],
    },

    # 21. Troubleshooting
    {
        "title": "Troubleshooting — die häufigsten Stolpersteine",
        "bullets": [
            "Fehlercode / Symptom  →  Ursache  →  schnelle Lösung",
        ],
        "table": {
            "columns": ["Symptom", "Ursache", "Lösung"],
            "rows": [
                ["AADSTS50011", "Redirect-URI stimmt nicht", "URI exakt eintragen (localhost + Prod)"],
                ["AADSTS65001", "Admin-Consent fehlt", "'Grant admin consent' klicken"],
                ["AADSTS7000215", "Client Secret falsch/abgelaufen", "neues Secret, Value verwenden"],
                ["Graph 403 beim Anlegen", "Scope oder SP-Recht fehlt", "scp im Token (jwt.ms) + Benutzerrecht prüfen"],
                ["Login-Schleife (Cloud)", "Cookie nicht secure / kein trust proxy", "secure: true + trust proxy setzen"],
            ],
        },
        "notes": [
            "Diese Tabelle ist als Nachschlage-Folie gedacht — nicht vorlesen, sondern stehen lassen.",
            "AADSTS50011 ist mit Abstand am häufigsten: Redirect-URI muss zeichengenau übereinstimmen (Schema, Port, Pfad, kein/ein Trailing-Slash).",
            "Graph 403 sauber diagnostizieren: Erst scp im Token prüfen (App-Seite), dann die SharePoint-Berechtigung des angemeldeten Benutzers (Benutzer-Seite). Delegated = beide müssen passen.",
            "Login-Schleife in der Cloud ist fast immer das Cookie-/Proxy-Thema von der Pflichtschritte-Folie.",
        ],
    },

    # 22. Zusammenfassung
    {
        "title": "Zusammenfassung / Checkliste",
        "bullets": [
            "App-Reg: Web-Plattform, Redirect …/auth/redirect, Secret, Delegated-Permissions + Consent",
            "Scaffolding: npm + TypeScript + Express + @azure/msal-node (kein Yeoman/gulp)",
            "Auth: ConfidentialClientApplication, Auth-Code-Flow + PKCE, Token in der Session",
            "CRUD über Graph: Liste = Sites.Manage.All, Einträge = Sites.ReadWrite.All",
            "Deploy: App Service + App Settings + Prod-Redirect-URI + secure Cookies",
            "Debug: lokal tsx + launch.json + jwt.ms · Cloud Log stream + App Insights",
        ],
        "notes": [
            "Eine Folie als Mitnehm-Zusammenfassung — die sechs Stationen des Bauwegs.",
            "Roter Faden noch einmal: Identität (App-Reg) → Werkzeug (Scaffolding) → Anmeldung (MSAL) → Daten (Graph-CRUD) → Betrieb (Deploy) → Diagnose (Debug).",
            "Die ausführliche Schritt-für-Schritt-Fassung mit allen Code-Snippets steht in anleitung.md.",
            "Fragen sammeln; wer mag, baut die App selbst anhand der Anleitung nach.",
        ],
    },
]

# ---------------------------------------------------------------------------
# Theme: Azure-blau, klare Hierarchie, kein Branding/Logo (s. Docstring).
# ---------------------------------------------------------------------------
COLOR_PRIMARY = RGBColor(0x00, 0x78, 0xD4)  # Azure Blue
COLOR_DARK    = RGBColor(0x1F, 0x2D, 0x54)  # Deep Navy (Header-/Title-Block)
COLOR_ACCENT  = RGBColor(0x50, 0xE6, 0xFF)  # Cyan (Workshop-Label)
COLOR_TEXT    = RGBColor(0x24, 0x24, 0x24)
COLOR_MUTED   = RGBColor(0x59, 0x59, 0x59)
COLOR_RULE    = RGBColor(0xD0, 0xD7, 0xDE)
COLOR_WHITE   = RGBColor(0xFF, 0xFF, 0xFF)

# 16:9-Layout. Wir bauen alle Folien aus dem Blank-Layout selbst auf, damit die
# 4:3-Default-Placeholder von python-pptx uns nicht in die Quere kommen.
SLIDE_WIDTH       = Inches(13.333)
SLIDE_HEIGHT      = Inches(7.5)
MARGIN_X          = Inches(0.7)
CONTENT_WIDTH     = SLIDE_WIDTH - 2 * MARGIN_X
HEADER_HEIGHT     = Inches(1.1)
ACCENT_HEIGHT     = Inches(0.08)
BODY_TOP          = HEADER_HEIGHT + Inches(0.4)
FOOTER_Y          = Inches(7.0)
BODY_BOTTOM       = FOOTER_Y - Inches(0.15)

TITLE_FONT_SIZE   = Pt(34)
BULLET_FONT_SIZE  = Pt(22)
SUB_BULLET_SIZE   = Pt(19)
INTRO_TITLE_SIZE  = Pt(54)
INTRO_LABEL_SIZE  = Pt(14)
INTRO_BULLET_SIZE = Pt(24)
FOOTER_FONT_SIZE  = Pt(10)

FONT_TITLE        = "Segoe UI Semibold"
FONT_BODY         = "Segoe UI"
WORKSHOP_LABEL    = "Developer Workshop: Azure & M365 · 2026"

BULLET_GLYPH      = "▸"
SUB_PREFIX_HINTS  = ("→", " ", "\t")

# Tabellen (Referenz-Folien)
COLOR_OK          = RGBColor(0x13, 0x73, 0x33)  # Häkchen-Grün
COLOR_NO          = RGBColor(0xB8, 0xC0, 0xC8)  # dezentes Grau für "nicht enthalten"
TABLE_ROW_ALT     = RGBColor(0xEF, 0xF4, 0xFA)  # Zebra-Streifen hell
TABLE_HEADER_SIZE = Pt(13)
TABLE_LABEL_SIZE  = Pt(12)
TABLE_CELL_SIZE   = Pt(12)
CAPTION_FONT_SIZE = Pt(15)


def _blank_slide(prs: Presentation):
    return prs.slides.add_slide(prs.slide_layouts[6])  # Blank


def _add_rect(slide, left, top, width, height, fill_color):
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    shape.line.fill.background()
    try:
        shape.shadow.inherit = False
    except AttributeError:
        pass
    return shape


def _new_textbox(slide, left, top, width, height, *, vertical=MSO_ANCHOR.TOP):
    box = slide.shapes.add_textbox(left, top, width, height)
    tf = box.text_frame
    tf.margin_left = Emu(0)
    tf.margin_right = Emu(0)
    tf.margin_top = Emu(0)
    tf.margin_bottom = Emu(0)
    tf.word_wrap = True
    tf.vertical_anchor = vertical
    return box


def _set_run(run, text, *, font, size, color, bold=False):
    run.text = text
    run.font.name = font
    run.font.size = size
    run.font.color.rgb = color
    run.font.bold = bold


def _add_header(slide, title: str) -> None:
    _add_rect(slide, Emu(0), Emu(0), SLIDE_WIDTH, HEADER_HEIGHT, COLOR_DARK)
    _add_rect(slide, Emu(0), HEADER_HEIGHT, SLIDE_WIDTH, ACCENT_HEIGHT, COLOR_PRIMARY)
    box = _new_textbox(
        slide, MARGIN_X, Emu(0),
        CONTENT_WIDTH, HEADER_HEIGHT,
        vertical=MSO_ANCHOR.MIDDLE,
    )
    p = box.text_frame.paragraphs[0]
    _set_run(p.add_run(), title, font=FONT_TITLE, size=TITLE_FONT_SIZE,
             color=COLOR_WHITE, bold=True)


def _add_footer(slide, page: int, total: int) -> None:
    _add_rect(slide, MARGIN_X, FOOTER_Y, CONTENT_WIDTH, Emu(9525), COLOR_RULE)
    label_box = _new_textbox(slide, MARGIN_X, FOOTER_Y + Inches(0.08),
                             Inches(9), Inches(0.3))
    _set_run(label_box.text_frame.paragraphs[0].add_run(),
             WORKSHOP_LABEL, font=FONT_BODY, size=FOOTER_FONT_SIZE, color=COLOR_MUTED)
    page_box = _new_textbox(slide, SLIDE_WIDTH - MARGIN_X - Inches(2),
                            FOOTER_Y + Inches(0.08), Inches(2), Inches(0.3))
    p = page_box.text_frame.paragraphs[0]
    p.alignment = PP_ALIGN.RIGHT
    _set_run(p.add_run(), f"{page} / {total}", font=FONT_BODY,
             size=FOOTER_FONT_SIZE, color=COLOR_MUTED)


def _is_sub_bullet(line: str) -> bool:
    return line.startswith("   ") or line.lstrip().startswith(SUB_PREFIX_HINTS[0])


def _add_body(slide, bullets: list) -> None:
    body_height = BODY_BOTTOM - BODY_TOP
    box = _new_textbox(slide, MARGIN_X, BODY_TOP, CONTENT_WIDTH, body_height)
    tf = box.text_frame
    for i, line in enumerate(bullets):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        if i > 0:
            p.space_before = Pt(8)
        if _is_sub_bullet(line):
            _set_run(p.add_run(), "     ", font=FONT_BODY, size=SUB_BULLET_SIZE,
                     color=COLOR_MUTED)
            _set_run(p.add_run(), line.lstrip(), font=FONT_BODY,
                     size=SUB_BULLET_SIZE, color=COLOR_MUTED)
        else:
            _set_run(p.add_run(), f"{BULLET_GLYPH}  ", font=FONT_BODY,
                     size=BULLET_FONT_SIZE, color=COLOR_PRIMARY, bold=True)
            _set_run(p.add_run(), line, font=FONT_BODY,
                     size=BULLET_FONT_SIZE, color=COLOR_TEXT)


def _set_speaker_notes(slide, notes: list) -> None:
    if not notes:
        return
    # Inline-Aufzählungen (" 1)", " 2)", ...) auf eigene Zeile umbrechen,
    # damit sie in den Speaker Notes optisch hervorstechen.
    rendered = [re.sub(r" (\d+\)) ", r"\n\1 ", line) for line in notes]
    slide.notes_slide.notes_text_frame.text = "\n".join(rendered)


def _add_caption(slide, lines: list):
    """Kurze Erläuterungs-/Legenden-Zeilen über einer Tabelle. Gibt die
    y-Position zurück, ab der die Tabelle beginnen darf."""
    line_h = Inches(0.32)
    box = _new_textbox(slide, MARGIN_X, BODY_TOP, CONTENT_WIDTH, line_h * len(lines))
    tf = box.text_frame
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        _set_run(p.add_run(), line, font=FONT_BODY, size=CAPTION_FONT_SIZE, color=COLOR_MUTED)
    return BODY_TOP + line_h * len(lines) + Inches(0.18)


def _style_cell(cell, fill):
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    cell.margin_left = Inches(0.10)
    cell.margin_right = Inches(0.08)
    cell.margin_top = Emu(0)
    cell.margin_bottom = Emu(0)
    cell.fill.solid()
    cell.fill.fore_color.rgb = fill


def _add_table(slide, columns: list, rows: list, top) -> None:
    n_rows = len(rows) + 1
    n_cols = len(columns)
    height = BODY_BOTTOM - top
    gfx = slide.shapes.add_table(n_rows, n_cols, MARGIN_X, top, CONTENT_WIDTH, height)
    table = gfx.table
    table.first_row = False      # eigenes Header-Styling, kein Theme-Banding
    table.horz_banding = False

    first_w = Inches(3.6)
    rest_w = Emu(int((CONTENT_WIDTH - first_w) / (n_cols - 1)))
    table.columns[0].width = first_w
    for c in range(1, n_cols):
        table.columns[c].width = rest_w

    row_h = Emu(int(height / n_rows))
    for r in range(n_rows):
        table.rows[r].height = row_h

    # Header-Zeile
    for c, label in enumerate(columns):
        cell = table.cell(0, c)
        _style_cell(cell, COLOR_DARK)
        cell.text_frame.word_wrap = True
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT
        _set_run(p.add_run(), label, font=FONT_TITLE, size=TABLE_HEADER_SIZE,
                 color=COLOR_WHITE, bold=True)

    # Datenzeilen
    for r, row in enumerate(rows, start=1):
        fill = TABLE_ROW_ALT if (r % 2 == 0) else COLOR_WHITE
        for c, val in enumerate(row):
            cell = table.cell(r, c)
            _style_cell(cell, fill)
            cell.text_frame.word_wrap = True
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT
            bold = (c == 0)
            _set_run(p.add_run(), val, font=FONT_BODY,
                     size=TABLE_LABEL_SIZE if c == 0 else TABLE_CELL_SIZE,
                     color=COLOR_TEXT, bold=bold)


def add_title_slide(prs: Presentation, title: str, subtitle_lines: list,
                    notes: list | None = None) -> None:
    slide = _blank_slide(prs)
    block_width = Inches(5.8)
    _add_rect(slide, Emu(0), Emu(0), block_width, SLIDE_HEIGHT, COLOR_DARK)
    _add_rect(slide, block_width, Emu(0), Inches(0.15), SLIDE_HEIGHT, COLOR_PRIMARY)

    label_box = _new_textbox(slide, Inches(0.7), Inches(0.8),
                             block_width - Inches(1.4), Inches(0.4))
    _set_run(label_box.text_frame.paragraphs[0].add_run(),
             "WORKSHOP", font=FONT_TITLE, size=INTRO_LABEL_SIZE,
             color=COLOR_ACCENT, bold=True)

    title_box = _new_textbox(slide, Inches(0.7), Inches(2.2),
                             block_width - Inches(1.4), Inches(4.0))
    p = title_box.text_frame.paragraphs[0]
    _set_run(p.add_run(), title, font=FONT_TITLE,
             size=INTRO_TITLE_SIZE, color=COLOR_WHITE, bold=True)

    sub_left = block_width + Inches(0.6)
    sub_box = _new_textbox(slide, sub_left, Inches(2.6),
                           SLIDE_WIDTH - sub_left - Inches(0.7), Inches(4))
    for i, line in enumerate(subtitle_lines):
        p = sub_box.text_frame.paragraphs[0] if i == 0 else sub_box.text_frame.add_paragraph()
        if i > 0:
            p.space_before = Pt(14)
        _set_run(p.add_run(), line, font=FONT_BODY,
                 size=INTRO_BULLET_SIZE, color=COLOR_TEXT)

    foot_box = _new_textbox(slide, sub_left, Inches(6.8),
                            SLIDE_WIDTH - sub_left - Inches(0.7), Inches(0.3))
    _set_run(foot_box.text_frame.paragraphs[0].add_run(),
             WORKSHOP_LABEL, font=FONT_BODY, size=FOOTER_FONT_SIZE, color=COLOR_MUTED)
    _set_speaker_notes(slide, notes)


def add_content_slide(prs: Presentation, title: str, bullets: list,
                     page: int, total: int, notes: list | None = None,
                     table: dict | None = None) -> None:
    slide = _blank_slide(prs)
    _add_header(slide, title)
    if table:
        top = _add_caption(slide, bullets) if bullets else BODY_TOP
        _add_table(slide, table["columns"], table["rows"], top)
    else:
        _add_body(slide, bullets)
    _add_footer(slide, page, total)
    _set_speaker_notes(slide, notes)


def main() -> None:
    parser = argparse.ArgumentParser(description="Build the slide deck.")
    parser.add_argument(
        "--output", "-o",
        default="slides.pptx",
        help="Output filename (default: slides.pptx). Use a different name if the file is locked.",
    )
    args = parser.parse_args()

    out_path = Path(__file__).parent / args.output
    prs = Presentation()
    prs.slide_width  = SLIDE_WIDTH
    prs.slide_height = SLIDE_HEIGHT

    total = len(SLIDES)
    first = SLIDES[0]
    add_title_slide(prs, first["title"], first["bullets"], first.get("notes"))

    for idx, slide in enumerate(SLIDES[1:], start=2):
        add_content_slide(prs, slide["title"], slide["bullets"],
                          idx, total, slide.get("notes"), slide.get("table"))

    prs.save(out_path)
    print(f"Slides geschrieben: {out_path}  ({len(SLIDES)} Folien)")


if __name__ == "__main__":
    main()
