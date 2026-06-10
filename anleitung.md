# Azure-Webanwendung mit delegiertem SharePoint-Zugriff (TypeScript / Node.js)

Schritt-für-Schritt-Anleitung zum **Selberbauen**. Ziel: eine Web-App, bei der sich ein
Benutzer anmeldet, **eine SharePoint-Site auswählt** und in einer **SharePoint-Liste**
arbeitet — Liste anlegen, Einträge anlegen, bearbeiten, löschen.

Die App handelt dabei **im Namen des angemeldeten Benutzers** (*delegated permissions*) —
nicht als anonymer Hintergrunddienst. Das ist der Gegenpol zum app-only-Beispiel mit
Managed Identity aus `praesentation-azure-function-from-scratch/`.

> Diese Datei ist die **Mitmach-Unterlage**. Das parallele Foliendeck (`slides.pptx`,
> erzeugt aus `build-slides.py`) erzählt dieselbe Geschichte für den Vortrag.

**Führt diese Anleitung zu einer funktionierenden App?** Ja. Wenn ihr ihr von oben nach unten
folgt, steht am Ende eine lauffähige Web-App **mit Oberfläche**: anmelden, Site suchen und
auswählen, Listen und Einträge anlegen, bearbeiten, löschen. Alle dafür nötigen Dateien sind
**vollständig** abgedruckt (`authConfig.ts`, `authProvider.ts`, `server.ts`, `session.d.ts`,
`routes/auth.ts`, `routes/app.ts`, `graph/sharePoint.ts`, `views/render.ts`). Weggelassen ist
nur wiederkehrendes Beiwerk wie `import`-Zeilen — woran ihr das erkennt, steht in Kap. 6. Den
Funktionstest dazu liefert Kap. 11 („Definition of Done“).

---

## Inhalt

1. [Was wir bauen — und wie es sich von SPFx unterscheidet](#1-was-wir-bauen)
2. [Architektur in einem Bild](#2-architektur)
3. [Voraussetzung A — Werkzeuge auf dem Rechner](#3-voraussetzung-a--werkzeuge)
4. [Voraussetzung B — was in Azure / Entra ID angelegt wird](#4-voraussetzung-b--azure--entra-id)
5. [Scaffolding — die Werkzeuge statt Yeoman + gulp](#5-scaffolding)
6. [Projektstruktur](#6-projektstruktur)
7. [Konfiguration (.env + authConfig)](#7-konfiguration)
8. [Authentifizierung mit MSAL Node](#8-authentifizierung)
9. [Site auswählen (Microsoft Graph)](#9-site-auswählen)
10. [Liste, Einträge, Routen & Oberfläche](#10-liste--einträge-crud)
11. [Lokal starten & debuggen](#11-lokal-starten--debuggen)
12. [Deployment nach Azure App Service](#12-deployment)
13. [In der Cloud debuggen](#13-in-der-cloud-debuggen)
14. [Sicherheit & Least Privilege](#14-sicherheit--least-privilege)
15. [Troubleshooting](#15-troubleshooting)
16. [Checkliste](#16-checkliste)

---

## 1. Was wir bauen

Eine **server-seitige Web-Anwendung** in TypeScript, die auf **Node.js** läuft. Server-seitig
heißt: Es gibt einen kleinen Webserver (Express), der die Anmeldung abwickelt, Tokens hält
und die Aufrufe an SharePoint macht. Der Browser zeigt nur die Oberfläche.

In der Sprache der Microsoft-Identity-Plattform ist das ein **Confidential Client** — eine
App, die ein Geheimnis (Client Secret oder Zertifikat) *sicher auf dem Server* aufbewahren
kann. Sie meldet Benutzer über den **OAuth2 Authorization-Code-Flow (mit PKCE)** an und ruft
**Microsoft Graph** mit einem Token auf, das die Rechte *des angemeldeten Benutzers* trägt.

### Lokal entwickeln, in Azure betreiben

Die App läuft am Ende **in Azure** (App Service) — das ist das Ziel. Dass in den nächsten
Kapiteln trotzdem ständig `localhost` auftaucht, hat einen Grund: Man **entwickelt und testet
zuerst lokal** und **deployt dann nach Azure**. Das sind zwei Phasen derselben App, kein
Widerspruch:

| Phase | Wo läuft die App? | URL | Wann |
|---|---|---|---|
| **Entwicklung** | euer Rechner (`npm run dev`) | `http://localhost:3000` | beim Bauen, Testen, Debuggen (Kap. 5–11) |
| **Betrieb** | **Azure App Service** | `https://<app>.azurewebsites.net` | nach dem Deployment (Kap. 12–13) |

Warum nicht gleich in Azure? Lokal ist der Entwicklungs-Loop **viel schneller**: Code ändern,
Sekunden später testen, Breakpoints direkt in den `.ts`-Dateien — ohne bei jeder Änderung zu
deployen. Erst wenn es lokal funktioniert, geht es in die Cloud.

Deshalb trägt die App-Registration später **beide** Redirect-URIs nebeneinander ein:
`http://localhost:3000/auth/redirect` (Entwicklung) **und**
`https://<app>.azurewebsites.net/auth/redirect` (Betrieb). Genau **eine** Code-Basis,
nur die Umgebungsvariablen wechseln (Kap. 7).

### Warum nicht einfach ein SPFx-Web-Part?

Ihr kennt SPFx — deshalb der direkte Vergleich. Es ist dieselbe Aufgabe (Daten in einer
SP-Liste bearbeiten), aber an einer anderen Stelle und mit anderem Werkzeug:

| Aspekt | SPFx-Web-Part | Diese Node.js-Web-App |
|---|---|---|
| Wo läuft der Code? | Im Kontext der SharePoint-Seite (Browser) | Auf **eurem** Server (Azure App Service) |
| Scaffolding | Yeoman (`yo @microsoft/sharepoint`) + gulp | npm + TypeScript + Express (siehe Kap. 5) |
| Anmeldung / Token | liefert das SPFx-Framework (`AadHttpClient`, `MSGraphClient`) | **ihr** mit MSAL Node selbst |
| App-Registration | meist keine eigene (geteilter SP-Service-Principal) | **eigene** App-Registration + Redirect-URI + Secret |
| Hosting | im SharePoint-App-Katalog | eigener Webserver, eigenes Deployment |
| Berechtigungen | im `package-solution.json` deklariert, Admin gibt frei | in der App-Registration deklariert, Admin gibt frei |

Kurz: Bei SPFx nimmt euch die Plattform Anmeldung, Token und Hosting ab. Hier macht ihr
diese drei Dinge selbst — dafür seid ihr nicht an die SharePoint-Seite gebunden.

### Delegated vs. Application — warum delegated?

- **Delegated** (unser Fall): Es sitzt ein **angemeldeter Benutzer** vor dem Bildschirm.
  Das Token trägt seine Identität. SharePoint filtert serverseitig nach **seinen** Rechten —
  die App sieht nur, was der Benutzer ohnehin sehen darf.
- **Application** (app-only): Kein Benutzer, die App handelt als sie selbst. Das ist der Weg
  für Hintergrund-Jobs (Function + Managed Identity, siehe Schwester-Unterlage).

Faustregel: **Sitzt ein Mensch davor und klickt? → delegated.**

---

## 2. Architektur

```mermaid
sequenceDiagram
    participant U as Browser (Benutzer)
    participant A as Node.js-App (Express + MSAL)
    participant E as Entra ID (login.microsoftonline.com)
    participant G as Microsoft Graph
    participant S as SharePoint Online

    U->>A: 1. /auth/signin
    A->>E: 2. Auth-Code-URL (Scopes, PKCE-Challenge)
    E->>U: 3. Login + Consent
    U->>A: 4. Redirect mit Code an /auth/redirect
    A->>E: 5. Code + PKCE-Verifier -> Access-Token
    E-->>A: 6. Token (mit Benutzer-Claims)
    A->>G: 7. GET/POST/PATCH/DELETE mit Bearer-Token
    G->>S: 8. Graph spricht mit SharePoint
    S-->>G: 9. Daten / Ergebnis
    G-->>A: 10. JSON
    A-->>U: 11. Oberfläche aktualisiert
```

Merke: Der Browser bekommt **nie** das Geheimnis zu sehen. Das Client Secret lebt nur im
Server-Prozess. Der Browser hält nur eine Session-Cookie.

---

## 3. Voraussetzung A — Werkzeuge

Auf dem Entwicklungsrechner installieren:

| Werkzeug | Wozu | Prüfen mit |
|---|---|---|
| **Node.js LTS** (≥ 20) | Laufzeit + `npm` | `node -v` und `npm -v` |
| **VS Code** | Editor, Debugger, Azure-Extensions | — |
| **Git** | Versionierung, Deployment-Optionen | `git --version` |
| **Azure CLI** (`az`) | App-Registration + Deployment per Kommandozeile | `az version` |
| **Azure-Account** | Abo zum Hosten der App | Portal-Login |
| **Microsoft-365-Tenant** | mit SharePoint Online + Rechten zum App-Registrieren | Portal-Login |

Optional, aber praktisch:

- **VS Code Extension „Azure App Service"** — Deployment per Rechtsklick.
- **VS Code Extension „Azure Resources"** — Ressourcen verwalten.
- **Azure Developer CLI** (`azd`) — falls ihr Infrastruktur + Deployment als ein Paket wollt.

Für das Anlegen der App-Registration braucht ihr im Tenant mindestens die Rolle
**Application Developer**; für den **Admin-Consent** der Berechtigungen einen **Global
Administrator** oder **Privileged Role Administrator**.

---

## 4. Voraussetzung B — Azure / Entra ID

Hier entsteht die **Identität eurer App**. Das ist der Teil, den SPFx euch sonst abnimmt.

### 4.1 App-Registration anlegen (Portal)

**Microsoft Entra ID → App registrations → New registration**:

| Feld | Wert |
|---|---|
| Name | `SP-List-Editor` (oder ähnlich) |
| Supported account types | *Accounts in this organizational directory only* (Single-Tenant genügt) |
| Redirect URI – Platform | **Web** |
| Redirect URI – Value | `http://localhost:3000/auth/redirect` |

Wichtig: Plattform **Web** (nicht „Single-page application"). Eine SPA wäre ein *Public
Client* ohne Secret — wir bauen aber einen Server, der ein Secret halten kann.

Nach dem Anlegen unter **Overview** notieren:
- **Application (client) ID**
- **Directory (tenant) ID**

### 4.2 Client Secret erzeugen

**Certificates & secrets → Client secrets → New client secret** → kurze Laufzeit wählen →
den **Value** (nicht die Secret-ID!) sofort kopieren. Er wird nur **einmal** angezeigt.

> Für Produktion: lieber ein **Zertifikat** statt eines Secrets, und das Secret/Zertifikat
> in **Azure Key Vault** statt in einer Datei. Siehe Kapitel 14.

### 4.3 API-Berechtigungen (delegated) hinzufügen

**API permissions → Add a permission → Microsoft Graph → Delegated permissions**:

| Permission | Consent | Wofür |
|---|---|---|
| `User.Read` | User-Consent | Anmeldung + Profil (Name, UPN) |
| `Sites.Read.All` | **Admin-Consent** | Sites suchen / auswählen, Listen lesen |
| `Sites.Manage.All` | **Admin-Consent** | **Liste anlegen** + Einträge anlegen/ändern/löschen |

Dann **„Grant admin consent for &lt;Tenant&gt;"** klicken.

**Warum diese drei?** Die nötige Berechtigung hängt an der Operation (Details in Kap. 10):

- Einträge anlegen/ändern/löschen → `Sites.ReadWrite.All`
- eine **Liste** (den Container) anlegen → `Sites.Manage.All`
- Sites suchen/lesen → `Sites.Read.All`

`Sites.Manage.All` ist die mächtigste davon und deckt das Schreiben der Einträge bereits ab.
Wir deklarieren `User.Read` + `Sites.Read.All` + `Sites.Manage.All` — damit sind alle sechs
Operationen abgedeckt. Wer das Feature „Liste anlegen" weglässt, kommt mit
`Sites.ReadWrite.All` statt `Sites.Manage.All` aus.

> **Delegated heißt doppelte Hürde:** Die App *darf* (Scope) **und** der angemeldete
> Benutzer *muss* auf der Site berechtigt sein. Ein Leser kann mit dieser App nichts
> löschen, auch wenn der Scope `Sites.Manage.All` lautet.

### 4.4 Dasselbe per Azure CLI (Alternative)

```powershell
# App anlegen (Web-Plattform + Redirect-URI)
az ad app create `
  --display-name "SP-List-Editor" `
  --sign-in-audience AzureADMyOrg `
  --web-redirect-uris "http://localhost:3000/auth/redirect"

# Client-ID merken
$appId = az ad app list --display-name "SP-List-Editor" --query "[0].appId" -o tsv

# Client Secret erzeugen (Value erscheint nur jetzt)
az ad app credential reset --id $appId --append --years 1

# Hinweis: API-Permissions + Admin-Consent sind per CLI fummelig
# (az ad app permission add/grant). Für den Workshop im Portal schneller & sichtbarer.
```

---

## 5. Scaffolding

Das ist genau der Teil, der bei SPFx anders aussieht. **Kein Yeoman-Generator, kein gulp.**
Stattdessen die normale Node-Werkzeugkette:

| Werkzeug | Rolle | SPFx-Pendant |
|---|---|---|
| `npm init` | Projekt + `package.json` anlegen | `yo @microsoft/sharepoint` |
| **TypeScript** (`tsc`) | Typen + Kompilieren nach JS | (in SPFx schon dabei) |
| **tsx** | TS direkt ausführen + Watch im Dev | `gulp serve` |
| **Express** | der Webserver | (SharePoint-Seite hostet sonst) |
| **@azure/msal-node** | Anmeldung + Tokens | `AadHttpClient` / `MSGraphClient` |

### Variante 1 — manuell (durchsichtig, KISS)

```powershell
mkdir sp-list-editor; cd sp-list-editor
npm init -y

# Laufzeit-Abhängigkeiten
npm install express express-session @azure/msal-node dotenv

# Dev-Abhängigkeiten (TypeScript-Werkzeug + Typen)
npm install -D typescript tsx @types/node @types/express @types/express-session

# tsconfig erzeugen
npx tsc --init
```

`package.json` um Skripte ergänzen:

```jsonc
{
  "type": "module",
  "scripts": {
    "dev":   "tsx watch src/server.ts",   // Entwicklung mit Auto-Reload
    "build": "tsc",                         // nach dist/ kompilieren
    "start": "node dist/server.js"          // Produktion (App Service)
  }
}
```

`tsconfig.json` — die wichtigen Felder:

```jsonc
{
  "compilerOptions": {
    "target": "ES2022",
    "module": "NodeNext",
    "moduleResolution": "NodeNext",
    "outDir": "dist",
    "rootDir": "src",
    "strict": true,
    "sourceMap": true,        // wichtig fürs Debuggen (Breakpoints in .ts)
    "esModuleInterop": true
  },
  "include": ["src/**/*"]
}
```

### Variante 2 — Generator

```powershell
# Fertiges TypeScript-Express-Gerüst
npx express-generator-typescript sp-list-editor
```

…danach MSAL Node + die Auth-Dateien (Kap. 8) ergänzen.

### Variante 3 — offizielles Microsoft-Sample als Vorlage

Das Repo **`Azure-Samples/ms-identity-node`** zeigt denselben Confidential-Client-Flow
(in JavaScript). Gut zum Abgucken der Auth-Logik; die SharePoint-CRUD-Teile (Kap. 9–10)
kommen von euch dazu.

> **Empfehlung fürs Lernen:** Variante 1. Ihr seht jeden Baustein und es gibt keine
> verdeckte Magie — das ist die transferierbare Kompetenz.

---

## 6. Projektstruktur

Ein schlankes, nachvollziehbares Layout (Variante 1):

```
sp-list-editor/
├── src/
│   ├── server.ts          // Express-Setup, Session, Routen-Registrierung
│   ├── authConfig.ts      // MSAL-Config aus Umgebungsvariablen
│   ├── auth/
│   │   └── authProvider.ts // Login, Redirect-Handler, Token holen (MSAL)
│   ├── graph/
│   │   └── sharePoint.ts   // Graph-Aufrufe: Sites, Listen, Einträge (CRUD)
│   ├── routes/
│   │   ├── auth.ts         // /auth/signin, /auth/redirect, /auth/signout
│   │   └── app.ts          // Startseite + /sites, /lists, /items (Kap. 10)
│   ├── views/
│   │   └── render.ts       // Minimal-Oberfläche: server-side HTML (Kap. 10)
│   └── types/
│       └── session.d.ts    // Typ-Erweiterung für req.session (Kap. 8)
├── .env                    // lokale Geheimnisse (NICHT committen!)
├── .gitignore              // .env, node_modules, dist
├── package.json
└── tsconfig.json
```

`.gitignore` mindestens:

```
node_modules/
dist/
.env
```

### Wie vollständig ist der Code in dieser Anleitung?

Kurze, ehrliche Ansage — sonst steht ihr beim Nachbauen vor Rätseln: Die Code-Blöcke hier
sind **Ausschnitte**, keine fertigen Dateien. Sie zeigen die **entscheidenden Zeilen**.
Weggelassen ist nur **Standard-Gerüst**, kein geheimer Spezialcode:

- `import`-Zeilen, die sich wiederholen (jede Datei importiert oben ihre Module),
- Parameter-Typen wie `req`/`res` — in den echten Dateien typisiert ihr sie als
  `express.Request` bzw. `express.Response` (TypeScript verlangt das im strict-Modus),
- triviale Fehlerbehandlung, die nach demselben Muster geht.

**Woher ihr das Fehlende wortwörtlich bekommt** — zwei Quellen, beide von Microsoft, also
ohne Raten und ohne KI:

| Quelle | Was ihr dort findet |
|---|---|
| Offizielles Tutorial *„Sign in users … Node.js & Express“* (Microsoft Learn) | Auth-Provider, Routen, Server-Bootstrap, Views — Datei für Datei zum Abtippen |
| Sample-Repo **`Azure-Samples/ms-identity-node`** | Dasselbe als lauffähiges Projekt zum Klonen und Vergleichen |

**Zuordnung** — welche Datei dieser Anleitung welcher im offiziellen Sample entspricht:

| Diese Anleitung | Offizielles Sample | Unterschied / was ihr anpasst |
|---|---|---|
| `src/authConfig.ts` | `authConfig.js` | TypeScript statt JS, sonst gleich |
| `src/auth/authProvider.ts` | `auth/AuthProvider.js` | benannte Funktionen statt einer Klasse |
| `src/routes/auth.ts` | `routes/auth.js` | identisches Muster (signin/redirect/signout) |
| `src/server.ts` | `app.js` | unten in Kap. 8 **vollständig** gezeigt |
| `src/graph/sharePoint.ts` | `fetch.js` | zusätzlich Listen-/Item-Endpunkte (Kap. 9–10) |

> **Eure Sicherheitsleine:** Ergänzt fehlende `import`s und Typen — wenn `npx tsc` **ohne
> Fehler** durchläuft, habt ihr nichts Wichtiges vergessen. TypeScript meldet jede fehlende
> Referenz sofort rot. Die wirklich tragenden Dateien (`server.ts`, `session.d.ts`) zeigen
> wir bewusst komplett, weil man Boilerplate-Verdrahtung nicht „erraten“ können soll.

---

## 7. Konfiguration

Alle Geheimnisse und tenant-spezifischen Werte kommen aus **Umgebungsvariablen** — nie
hartkodiert. Lokal über eine `.env`-Datei (mit `dotenv` geladen), in Azure über die
**App Settings** (Kap. 12).

`.env` (lokal):

```ini
CLIENT_ID=<Application-(client)-ID aus 4.1>
TENANT_ID=<Directory-(tenant)-ID aus 4.1>
CLIENT_SECRET=<Secret-Value aus 4.2>
CLOUD_INSTANCE=https://login.microsoftonline.com/
REDIRECT_URI=http://localhost:3000/auth/redirect
POST_LOGOUT_REDIRECT_URI=http://localhost:3000
GRAPH_API_ENDPOINT=https://graph.microsoft.com/
SESSION_SECRET=<lange Zufallszeichenkette>
```

`src/authConfig.ts`:

```ts
import 'dotenv/config';
import type { Configuration } from '@azure/msal-node';

export const msalConfig: Configuration = {
  auth: {
    clientId: process.env.CLIENT_ID!,
    authority: process.env.CLOUD_INSTANCE! + process.env.TENANT_ID!,
    clientSecret: process.env.CLIENT_SECRET!,
  },
};

export const REDIRECT_URI = process.env.REDIRECT_URI!;
export const POST_LOGOUT_REDIRECT_URI = process.env.POST_LOGOUT_REDIRECT_URI!;
export const GRAPH_ENDPOINT = process.env.GRAPH_API_ENDPOINT!;

// Scopes pro Bedarf — incremental consent
export const SCOPES_LOGIN = ['User.Read'];
export const SCOPES_SITES = ['Sites.Read.All'];
export const SCOPES_WRITE = ['Sites.Manage.All']; // deckt Liste anlegen + Item-CRUD ab
```

---

## 8. Authentifizierung

MSAL Node kapselt den ganzen OAuth2-Plumbing. Kern ist eine
**`ConfidentialClientApplication`** und der **Authorization-Code-Flow mit PKCE**:

1. `/auth/signin` erzeugt eine PKCE-Challenge und leitet zur Entra-Login-Seite um.
2. Nach Login schickt Entra einen **Code** an `/auth/redirect` (per `form_post`).
3. Die App tauscht **Code + PKCE-Verifier** gegen ein **Access-Token** und legt es in die
   Session.

Der Auth-Provider. Die `import`-Zeilen stehen oben in der Datei; die drei Funktionen sind
vollständig (Parameter-Typen für `req` der Lesbarkeit halber weggelassen, s. Kap. 6):

```ts
// src/auth/authProvider.ts
import * as msal from '@azure/msal-node';
import { msalConfig } from '../authConfig.js';

const cca = new msal.ConfidentialClientApplication(msalConfig);
const crypto = new msal.CryptoProvider();

export async function getAuthCodeUrl(req, scopes: string[], redirectUri: string) {
  const { verifier, challenge } = await crypto.generatePkceCodes();
  req.session.pkceVerifier = verifier;                 // Verifier in der Session merken
  return cca.getAuthCodeUrl({
    scopes,
    redirectUri,
    codeChallenge: challenge,
    codeChallengeMethod: 'S256',
    responseMode: msal.ResponseMode.FORM_POST,         // empfohlen für Confidential Clients
  });
}

export async function acquireTokenByCode(req, code: string, scopes: string[], redirectUri: string) {
  const result = await cca.acquireTokenByCode({
    code,
    scopes,
    redirectUri,
    codeVerifier: req.session.pkceVerifier,
  });
  req.session.account = result.account;
  req.session.accessToken = result.accessToken;
  return result;
}

// Token für weitere Scopes holen — OHNE erneutes Login (aus Cache/Refresh-Token).
// Vor jedem Graph-Aufruf benutzt (Kap. 9–10).
export async function getToken(req, scopes: string[]) {
  const result = await cca.acquireTokenSilent({ account: req.session.account, scopes });
  req.session.accessToken = result.accessToken;
  return result.accessToken;
}
```

Die zugehörigen Routen — vollständig:

```ts
// src/routes/auth.ts
import { Router } from 'express';
import { getAuthCodeUrl, acquireTokenByCode } from '../auth/authProvider.js';
import { REDIRECT_URI, SCOPES_LOGIN } from '../authConfig.js';

export const authRouter = Router();

authRouter.get('/signin', async (req, res, next) => {
  try { res.redirect(await getAuthCodeUrl(req, SCOPES_LOGIN, REDIRECT_URI)); }
  catch (e) { next(e); }
});

authRouter.post('/redirect', async (req, res, next) => {     // form_post -> POST
  try {
    await acquireTokenByCode(req, req.body.code, SCOPES_LOGIN, REDIRECT_URI);
    req.session.isAuthenticated = true;
    res.redirect('/');
  } catch (e) { next(e); }
});

authRouter.get('/signout', (req, res) => {
  req.session.destroy(() => res.redirect('/'));
});
```

Damit alles zusammenläuft, fehlt noch `src/server.ts` — die Datei, die Session, Body-Parser
und Router **verdrahtet**. Sie wurde oben nirgends gezeigt, hier deshalb **vollständig**:

```ts
// src/server.ts
import 'dotenv/config';
import express, { type ErrorRequestHandler } from 'express';
import session from 'express-session';
import { authRouter } from './routes/auth.js';
import { appRouter } from './routes/app.js';

const app = express();

app.set('trust proxy', 1);                       // hinter Azure-Proxy nötig (Kap. 12)
app.use(express.urlencoded({ extended: true })); // form_post-Redirect von Entra annehmen
app.use(express.json());

app.use(session({                                // hält PKCE-Verifier, Account, Token
  secret: process.env.SESSION_SECRET!,
  resave: false,
  saveUninitialized: false,
  cookie: { httpOnly: true, secure: process.env.NODE_ENV === 'production' },
}));

app.use('/auth', authRouter);                    // /auth/signin · /redirect · /signout
app.use('/', appRouter);                         // Oberfläche + /sites · /lists · /items

const onError: ErrorRequestHandler = (err, _req, res, _next) => {
  console.error(err);                            // landet im Log stream / App Insights
  res.status(500).send('Interner Fehler — Details im Server-Log.');
};
app.use(onError);

const port = process.env.PORT ?? 3000;
app.listen(port, () => console.log(`Server auf http://localhost:${port}`));
```

Ein letzter TypeScript-Stolperstein: Damit `req.session.pkceVerifier` & Co. **typisiert**
sind (sonst meckert `tsc`), legt ihr einmalig eine kleine Typ-Erweiterung an:

```ts
// src/types/session.d.ts
import 'express-session';
import type { AccountInfo } from '@azure/msal-node';

declare module 'express-session' {
  interface SessionData {
    pkceVerifier?: string;
    account?: AccountInfo;
    accessToken?: string;
    isAuthenticated?: boolean;
    siteId?: string;          // die in Kap. 9 gewählte Site
  }
}
```

Und so sieht eine **CRUD-Route** aus — sie holt mit `getToken` ein Token und ruft damit eine
Funktion aus `sharePoint.ts` (Kap. 9–10). Die übrigen Routen folgen exakt demselben Muster:

```ts
// src/routes/app.ts (Auszug — eine Route stellvertretend)
import { Router } from 'express';
import { getToken } from '../auth/authProvider.js';
import { SCOPES_WRITE } from '../authConfig.js';
import { createList } from '../graph/sharePoint.js';

export const appRouter = Router();

appRouter.post('/lists', async (req, res, next) => {
  try {
    const token = await getToken(req, SCOPES_WRITE);        // Token mit Schreib-Scope
    const list = await createList(token, req.session.siteId!, req.body.name);
    res.json(list);
  } catch (e) { next(e); }
});
```

> **Token-Auffrischung:** Für weitere Scopes (z. B. `Sites.Manage.All` erst beim ersten
> Schreibzugriff) nutzt `acquireTokenSilent({ account, scopes })`. MSAL holt das Token aus
> dem Cache oder per Refresh-Token. Bei `InteractionRequiredAuthError` schickt ihr den
> Benutzer erneut durch `/auth/signin` (dann mit den größeren Scopes).

---

## 9. Site auswählen

Der Benutzer soll die Ziel-Site wählen. Dafür durchsucht ihr SharePoint per Graph und
lasst ihn aus den Treffern auswählen. Die ausgewählte **`site-id`** speichert ihr in der
Session (oder persistent, falls die App sie dauerhaft merken soll).

```ts
// src/graph/sharePoint.ts  (Hilfsfunktion für GET)
async function graphGet(token: string, path: string) {
  const res = await fetch('https://graph.microsoft.com/v1.0' + path, {
    headers: { Authorization: `Bearer ${token}` },
  });
  if (!res.ok) throw new Error(`Graph ${res.status}: ${await res.text()}`);
  return res.json();
}

// Sites suchen (Scope: Sites.Read.All)
export async function searchSites(token: string, query: string) {
  const data = await graphGet(token, `/sites?search=${encodeURIComponent(query)}`);
  return data.value.map((s: any) => ({ id: s.id, name: s.displayName, url: s.webUrl }));
}
```

Die `site-id` von Graph ist ein zusammengesetzter String
(`{hostname},{siteCollectionId},{webId}`). Genau diesen Wert in den folgenden Aufrufen als
`{site-id}` verwenden.

> Alternativ direkt über die URL adressieren:
> `GET /sites/{hostname}:/sites/{pfad}` (z. B. `contoso.sharepoint.com:/sites/Marketing`).

---

## 10. Liste & Einträge (CRUD)

Alle Operationen laufen über Microsoft Graph. Die nötige delegierte Berechtigung pro
Aufruf:

| Operation | HTTP + Graph-Endpoint | Delegated Permission |
|---|---|---|
| Liste **anlegen** | `POST /sites/{site-id}/lists` | `Sites.Manage.All` |
| Listen **lesen** | `GET /sites/{site-id}/lists` | `Sites.Read.All` |
| Eintrag **anlegen** | `POST /sites/{site-id}/lists/{list-id}/items` | `Sites.ReadWrite.All` |
| Einträge **lesen** | `GET /sites/{site-id}/lists/{list-id}/items?expand=fields` | `Sites.Read.All` |
| Eintrag **bearbeiten** | `PATCH /sites/{site-id}/lists/{list-id}/items/{item-id}/fields` | `Sites.ReadWrite.All` |
| Eintrag **löschen** | `DELETE /sites/{site-id}/lists/{list-id}/items/{item-id}` | `Sites.ReadWrite.All` |

Die **schreibenden** CRUD-Funktionen. Bis auf die `import`-Zeile entfällt nichts Verstecktes;
`token` ist das Access-Token aus der Session (über `getToken`, Kap. 8). Die **lesenden**
Funktionen `listLists` und `listItems` folgen gleich darunter:

```ts
// Liste anlegen — POST /sites/{site-id}/lists  (Sites.Manage.All)
export async function createList(token: string, siteId: string, displayName: string) {
  return graphSend(token, 'POST', `/sites/${siteId}/lists`, {
    displayName,
    columns: [{ name: 'Priority', text: {} }],   // optionale Extra-Spalte
    list: { template: 'genericList' },
  });
}

// Eintrag anlegen — POST .../items  (Sites.ReadWrite.All)
export async function createItem(token: string, siteId: string, listId: string, fields: Record<string, unknown>) {
  return graphSend(token, 'POST', `/sites/${siteId}/lists/${listId}/items`, { fields });
}

// Eintrag bearbeiten — PATCH .../items/{id}/fields  (Sites.ReadWrite.All)
export async function updateItem(token: string, siteId: string, listId: string, itemId: string, fields: Record<string, unknown>) {
  return graphSend(token, 'PATCH', `/sites/${siteId}/lists/${listId}/items/${itemId}/fields`, fields);
}

// Eintrag löschen — DELETE .../items/{id}  (Sites.ReadWrite.All)
export async function deleteItem(token: string, siteId: string, listId: string, itemId: string) {
  return graphSend(token, 'DELETE', `/sites/${siteId}/lists/${listId}/items/${itemId}`);
}

// gemeinsamer Helfer
async function graphSend(token: string, method: string, path: string, body?: unknown) {
  const res = await fetch('https://graph.microsoft.com/v1.0' + path, {
    method,
    headers: {
      Authorization: `Bearer ${token}`,
      ...(body ? { 'Content-Type': 'application/json' } : {}),
    },
    body: body ? JSON.stringify(body) : undefined,
  });
  if (!res.ok) throw new Error(`Graph ${res.status}: ${await res.text()}`);
  return res.status === 204 ? null : res.json();   // DELETE liefert 204 ohne Body
}
```

> Wer es bequemer mag, kann statt `fetch` das SDK **`@microsoft/microsoft-graph-client`**
> nehmen (mit Typen). Wir zeigen hier bewusst die rohen REST-Aufrufe, damit Endpoint und
> Berechtigung sichtbar bleiben — kein verdecktes SDK.

### Die Lese-Funktionen (vollständig)

Damit die Oberfläche etwas anzeigen kann, fehlen in `src/graph/sharePoint.ts` noch die beiden
lesenden Funktionen — dieselbe Machart wie `searchSites` (Kap. 9):

```ts
// Listen einer Site lesen (Scope: Sites.Read.All)
export async function listLists(token: string, siteId: string) {
  const data = await graphGet(token, `/sites/${siteId}/lists`);
  return data.value.map((l: any) => ({ id: l.id, name: l.displayName }));
}

// Einträge einer Liste lesen (Scope: Sites.Read.All)
export async function listItems(token: string, siteId: string, listId: string) {
  const data = await graphGet(token, `/sites/${siteId}/lists/${listId}/items?expand=fields`);
  return data.value.map((i: any) => ({ id: i.id, fields: i.fields }));
}
```

> **Achtung, echter Stolperstein:** Microsoft Graph bearbeitet (`PATCH`) und löscht
> (`DELETE`) Einträge. Ein HTML-`<form>` im Browser kann aber **nur `GET` und `POST`**. Die
> Brücke: Der Browser schickt ein **`POST`** an eure Server-Route, und der **Server** ruft
> dann Graph mit `PATCH`/`DELETE` auf. Deshalb heißen die Routen unten `…/update` und
> `…/delete` (beide POST), obwohl Graph dahinter PATCH bzw. DELETE macht.

### Die übrigen Routen — `routes/app.ts` vollständig

In Kap. 8 war nur die `POST /lists`-Route als Auszug gezeigt. Hier die **komplette** Datei mit
allen Routen, die die Oberfläche bedient:

```ts
// src/routes/app.ts
import { Router, type Request, type Response, type NextFunction } from 'express';
import { getToken } from '../auth/authProvider.js';
import { SCOPES_SITES, SCOPES_WRITE } from '../authConfig.js';
import {
  searchSites, listLists, listItems,
  createList, createItem, updateItem, deleteItem,
} from '../graph/sharePoint.js';
import { renderPage } from '../views/render.js';

export const appRouter = Router();

// Schützt alle App-Routen: ohne Login -> zur Anmeldung
function requireAuth(req: Request, res: Response, next: NextFunction) {
  if (!req.session.isAuthenticated) return res.redirect('/auth/signin');
  next();
}

// Startseite — zeigt je nach Zustand: Anmelden / Site-Suche / Listen
appRouter.get('/', async (req, res, next) => {
  try {
    if (!req.session.isAuthenticated) return res.send(renderPage({ signedIn: false }));
    const token = await getToken(req, SCOPES_SITES);
    const lists = req.session.siteId ? await listLists(token, req.session.siteId) : [];
    res.send(renderPage({
      signedIn: true, user: req.session.account?.username,
      siteId: req.session.siteId, lists,
    }));
  } catch (e) { next(e); }
});

// Site suchen
appRouter.get('/sites', requireAuth, async (req, res, next) => {
  try {
    const token = await getToken(req, SCOPES_SITES);
    const sites = await searchSites(token, String(req.query.q ?? ''));
    res.send(renderPage({ signedIn: true, user: req.session.account?.username, sites }));
  } catch (e) { next(e); }
});

// Site auswählen -> in der Session merken
appRouter.post('/select-site', requireAuth, (req, res) => {
  req.session.siteId = req.body.siteId;
  res.redirect('/');
});

// Liste anlegen (Sites.Manage.All)
appRouter.post('/lists', requireAuth, async (req, res, next) => {
  try {
    const token = await getToken(req, SCOPES_WRITE);
    await createList(token, req.session.siteId!, req.body.name);
    res.redirect('/');
  } catch (e) { next(e); }
});

// Einträge einer Liste zeigen
appRouter.get('/lists/:listId/items', requireAuth, async (req, res, next) => {
  try {
    const token = await getToken(req, SCOPES_SITES);
    const items = await listItems(token, req.session.siteId!, req.params.listId);
    res.send(renderPage({
      signedIn: true, user: req.session.account?.username,
      siteId: req.session.siteId, listId: req.params.listId, items,
    }));
  } catch (e) { next(e); }
});

// Eintrag anlegen (Sites.ReadWrite.All)
appRouter.post('/lists/:listId/items', requireAuth, async (req, res, next) => {
  try {
    const token = await getToken(req, SCOPES_WRITE);
    await createItem(token, req.session.siteId!, req.params.listId, { Title: req.body.title });
    res.redirect(`/lists/${req.params.listId}/items`);
  } catch (e) { next(e); }
});

// Eintrag bearbeiten — Browser-POST, Server ruft Graph-PATCH
appRouter.post('/lists/:listId/items/:itemId/update', requireAuth, async (req, res, next) => {
  try {
    const token = await getToken(req, SCOPES_WRITE);
    await updateItem(token, req.session.siteId!, req.params.listId, req.params.itemId,
      { Title: req.body.title });
    res.redirect(`/lists/${req.params.listId}/items`);
  } catch (e) { next(e); }
});

// Eintrag löschen — Browser-POST, Server ruft Graph-DELETE
appRouter.post('/lists/:listId/items/:itemId/delete', requireAuth, async (req, res, next) => {
  try {
    const token = await getToken(req, SCOPES_WRITE);
    await deleteItem(token, req.session.siteId!, req.params.listId, req.params.itemId);
    res.redirect(`/lists/${req.params.listId}/items`);
  } catch (e) { next(e); }
});
```

### Eine Minimal-Oberfläche — `views/render.ts`

Bewusst schlicht: **server-seitig erzeugtes HTML, kein Template-Framework** (passt zur
KISS-Linie und spart eine weitere Abhängigkeit). Kein Schönheitspreis — aber alle sechs
Funktionen sind anklickbar. `esc()` schützt vor XSS, indem es HTML-Sonderzeichen entschärft:

```ts
// src/views/render.ts
type View = {
  signedIn: boolean;
  user?: string;
  siteId?: string;
  sites?: { id: string; name: string; url: string }[];
  lists?: { id: string; name: string }[];
  listId?: string;
  items?: { id: string; fields: { Title?: string } }[];
};

const esc = (s: unknown) =>
  String(s ?? '').replace(/[&<>"]/g, c =>
    ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]!);

export function renderPage(v: View): string {
  if (!v.signedIn) {
    return layout(`<h1>SP-List-Editor</h1><a href="/auth/signin">Anmelden</a>`);
  }
  let body = `<p>Angemeldet als <b>${esc(v.user)}</b> ·
    <a href="/auth/signout">Abmelden</a></p>`;

  // 1 · Site suchen
  body += `<h2>1 · SharePoint-Site wählen</h2>
    <form action="/sites" method="get">
      <input name="q" placeholder="Site suchen…" required>
      <button>Suchen</button>
    </form>`;
  if (v.sites) {
    body += `<ul>` + v.sites.map(s => `<li>${esc(s.name)} (${esc(s.url)})
      <form action="/select-site" method="post" style="display:inline">
        <input type="hidden" name="siteId" value="${esc(s.id)}">
        <button>auswählen</button>
      </form></li>`).join('') + `</ul>`;
  }

  // 2 · Listen der gewählten Site
  if (v.siteId) {
    body += `<h2>2 · Listen dieser Site</h2><ul>` +
      (v.lists ?? []).map(l =>
        `<li><a href="/lists/${esc(l.id)}/items">${esc(l.name)}</a></li>`).join('') +
      `</ul>
      <form action="/lists" method="post">
        <input name="name" placeholder="Name der neuen Liste" required>
        <button>Liste anlegen</button>
      </form>`;
  }

  // 3 · Einträge der gewählten Liste
  if (v.listId) {
    body += `<h2>3 · Einträge</h2>` +
      (v.items ?? []).map(i =>
        `<form action="/lists/${esc(v.listId)}/items/${esc(i.id)}/update" method="post">
          <input name="title" value="${esc(i.fields?.Title)}">
          <button>speichern</button>
          <button formaction="/lists/${esc(v.listId)}/items/${esc(i.id)}/delete">löschen</button>
        </form>`).join('') +
      `<form action="/lists/${esc(v.listId)}/items" method="post">
        <input name="title" placeholder="Titel des neuen Eintrags" required>
        <button>Eintrag anlegen</button>
      </form>`;
  }
  return layout(body);
}

function layout(inner: string): string {
  return `<!doctype html><html lang="de"><head><meta charset="utf-8">
    <title>SP-List-Editor</title>
    <style>body{font-family:Segoe UI,system-ui;margin:2rem;max-width:680px}
    button{cursor:pointer;margin:2px} input{padding:4px}</style>
    </head><body>${inner}</body></html>`;
}
```

Mit diesen drei Dateien (`sharePoint.ts` komplett, `app.ts`, `render.ts`) schließt sich der
Kreis: Die Routen rufen die Graph-Funktionen, die Oberfläche rendert das Ergebnis, und jeder
Button löst genau einen CRUD-Aufruf aus.

---

## 11. Lokal starten & debuggen

> **Das ist die Entwicklungsphase** — die App läuft hier auf eurem Rechner, damit ihr schnell
> bauen und debuggen könnt. Der Schritt nach **Azure** kommt direkt danach in Kap. 12.

### Starten

```powershell
npm run dev      # tsx watch -> Server auf http://localhost:3000
```

Im Browser `http://localhost:3000` öffnen → **Anmelden** → Microsoft-Login → zurück zur App.

Damit das lokal funktioniert, muss in der App-Registration die Redirect-URI
**`http://localhost:3000/auth/redirect`** stehen (Kap. 4.1). `http://localhost` ist die
**einzige** Ausnahme, für die Entra auch ohne HTTPS einen Redirect erlaubt.

### Definition of Done — woran ihr seht, dass die App wirklich läuft

Klickt diesen Pfad einmal komplett durch. Klappen alle sechs Schritte, ist die Anwendung
funktionsfähig:

1. `http://localhost:3000` zeigt **Anmelden** → nach dem Login erscheint euer Benutzername.
2. Im Suchfeld eine Site suchen → Trefferliste erscheint → **auswählen**.
3. Die Listen der Site werden angezeigt.
4. **Liste anlegen** → die neue Liste taucht in der Aufzählung auf.
5. In die Liste gehen → **Eintrag anlegen** → der Eintrag erscheint.
6. Eintrag **bearbeiten** (Titel ändern, speichern) und **löschen** → Anzeige aktualisiert sich.

Schlägt ein Schritt fehl, nennt Kap. 15 (Troubleshooting) die häufigsten Ursachen — und mit
dem Debugger aus [debuggen-fuer-einsteiger.md](debuggen-fuer-einsteiger.md) findet ihr den Rest.

### Mit dem VS-Code-Debugger (Breakpoints in TypeScript)

`.vscode/launch.json`:

```jsonc
{
  "version": "0.2.0",
  "configurations": [
    {
      "name": "Debug (tsx)",
      "type": "node",
      "request": "launch",
      "runtimeExecutable": "npx",
      "runtimeArgs": ["tsx", "src/server.ts"],
      "console": "integratedTerminal",
      "envFile": "${workspaceFolder}/.env"
    }
  ]
}
```

Dank `sourceMap: true` (Kap. 5) halten Breakpoints direkt in den `.ts`-Dateien. Setzt
einen Breakpoint in `/auth/redirect` und in `graphSend`, um Token und Antwort zu sehen.

> **Neu im Server-Debugging?** Wer bisher nur in den Edge Developer Tools (im Browser)
> debuggt hat, findet in [debuggen-fuer-einsteiger.md](debuggen-fuer-einsteiger.md) eine
> ausführliche Schritt-für-Schritt-Anleitung: Breakpoint setzen, `F5`, anhalten, Werte
> ansehen — alles Klick für Klick erklärt.

### Token-Inhalt prüfen

Loggt das Access-Token testweise und fügt es auf **https://jwt.ms** ein. Achtet auf:
- `scp` (scopes) — stehen `Sites.Manage.All` etc. drin?
- `upn` / `name` — die Identität des angemeldeten Benutzers.

So seht ihr sofort, ob ein 403 an einem **fehlenden Scope** (App-Seite) oder an
**fehlenden SharePoint-Rechten des Benutzers** liegt.

---

## 12. Deployment

Wir hosten die App in **Azure App Service** (Linux, Node). Drei Wege — sucht euch einen aus.

### Weg A — `az webapp up` (Einzeiler)

```powershell
npm run build    # nach dist/ kompilieren

az webapp up `
  --name sp-list-editor-<eindeutig> `
  --runtime "NODE:20-lts" `
  --sku B1 `
  --location westeurope
```

Das erzeugt Resource Group, App-Service-Plan und Web-App und lädt den Code hoch.

### Weg B — VS Code

Extension „Azure App Service" → Projekt-Rechtsklick → **Deploy to Web App…** → neue Web-App
anlegen → Runtime Node 20 LTS.

### Weg C — Azure Developer CLI

`azd init` (Template wählen) → `azd up` (legt Infrastruktur **und** Code in einem Rutsch an).

### Nach dem Deployment — drei Pflicht-Schritte

1. **App Settings setzen** (die `.env`-Werte gehören in Azure, nicht ins Repo):

   ```powershell
   az webapp config appsettings set `
     --name sp-list-editor-<eindeutig> --resource-group <rg> `
     --settings `
       CLIENT_ID=<...> TENANT_ID=<...> CLIENT_SECRET=<...> `
       CLOUD_INSTANCE=https://login.microsoftonline.com/ `
       REDIRECT_URI=https://sp-list-editor-<eindeutig>.azurewebsites.net/auth/redirect `
       POST_LOGOUT_REDIRECT_URI=https://sp-list-editor-<eindeutig>.azurewebsites.net `
       GRAPH_API_ENDPOINT=https://graph.microsoft.com/ `
       SESSION_SECRET=<lange Zufallszeichenkette>
   ```

2. **Produktiv-Redirect-URI** in der App-Registration ergänzen (Kap. 4.1, zusätzlich zu
   localhost):
   `https://sp-list-editor-<eindeutig>.azurewebsites.net/auth/redirect`

3. **Cookie-/Proxy-Einstellungen** für HTTPS hinter dem App-Service-Proxy. In `server.ts`:

   ```ts
   app.set('trust proxy', 1);
   app.use(session({
     secret: process.env.SESSION_SECRET!,
     resave: false,
     saveUninitialized: false,
     cookie: { httpOnly: true, secure: true },   // secure: true in Produktion
   }));
   ```

### Build in der Cloud (optional)

Wollt ihr **nicht** lokal kompilieren, lasst App Service per **Oryx** bauen:

```powershell
az webapp config appsettings set --name <app> --resource-group <rg> `
  --settings SCM_DO_BUILD_DURING_DEPLOYMENT=true
```

Dann führt App Service beim Deploy `npm install` + `npm run build` aus. Startkommando ggf.
auf `node dist/server.js` setzen (App Service → Configuration → General settings → Startup
Command).

---

## 13. In der Cloud debuggen

| Mittel | Wie | Wofür |
|---|---|---|
| **Log stream** | `az webapp log tail --name <app> --resource-group <rg>` oder Portal → *Log stream* | Live-`console.log`, Abstürze, Startfehler |
| **Logging aktivieren** | `az webapp log config --application-logging filesystem --level information …` | damit Logs überhaupt geschrieben werden |
| **Application Insights** | beim Erstellen aktivieren / nachrüsten | Requests, Fehlerrate, Exceptions, dauerhaft abfragbar (KQL) |
| **SSH/Console** | Portal → *SSH* | im Container nachsehen (`env`, Dateien, `node -v`) |

Typischer Ablauf bei „lokal geht's, in der Cloud nicht":
1. `az webapp log tail` offen lassen, Seite aufrufen, Fehler live mitlesen.
2. Meist ist es ein **Redirect-URI-Mismatch** (Prod-URI fehlt) oder eine **fehlende App
   Setting** (`CLIENT_SECRET`, `SESSION_SECRET`).

---

## 14. Sicherheit & Least Privilege

- **Secret nicht in den Code/Repo.** Lokal `.env` (in `.gitignore`), in Azure App Settings.
  Für Produktion: **Zertifikat** statt Secret, gelagert in **Key Vault**, von der App über
  eine **Managed Identity** gelesen — dann gibt es kein Secret zum Rotieren oder Verlieren.
- **Least Privilege bei den Scopes.** Nur anfordern, was das jeweilige Feature braucht
  (incremental consent, Kap. 7). Wer keine Listen anlegt, nimmt `Sites.ReadWrite.All` statt
  `Sites.Manage.All`.
- **`Sites.Selected` als Härtung.** Statt tenant-weiter `*.All`-Rechte lässt sich der Zugriff
  pro Site freischalten. Das ist mehr Einrichtungsaufwand (eigener Grant je Site), aber das
  saubere Modell für Produktion. Für den ersten Bau genügt der `*.All`-Weg.
- **HTTPS erzwingen, sichere Cookies** (`secure`, `httpOnly`, `sameSite`), `trust proxy` (Kap. 12).
- **`SESSION_SECRET`** lang und zufällig; im Token-Cache liegen Zugangstokens.

---

## 15. Troubleshooting

| Symptom | Ursache | Lösung |
|---|---|---|
| `AADSTS50011` Redirect-URI stimmt nicht | URI in der App-Reg ≠ aufgerufene URI | URI **exakt** (Schema, Port, Pfad) eintragen — localhost **und** Prod |
| `AADSTS65001` Consent fehlt | `Sites.*`-Permission nicht admin-konsentiert | „Grant admin consent" klicken (Kap. 4.3) |
| `AADSTS7000215` invalid client secret | Secret falsch/abgelaufen/Secret-ID statt Value | neues Secret, **Value** in App Settings |
| Graph **403** beim Anlegen | Scope fehlt **oder** Benutzer ohne SP-Recht | `scp` im Token prüfen (jwt.ms); SP-Berechtigung des Benutzers prüfen |
| Graph **401** | Token abgelaufen/falscher Scope | `acquireTokenSilent`, ggf. neu anmelden |
| Login-Schleife / leere Session in der Cloud | Cookie nicht `secure` / kein `trust proxy` | Kap. 12, Schritt 3 |
| `POST /auth/redirect` 404/Body leer | `express.urlencoded` fehlt / Response-Mode | `app.use(express.urlencoded({ extended: true }))`, `form_post` |

---

## 16. Checkliste

- [ ] Node LTS, VS Code, Azure CLI installiert
- [ ] App-Registration angelegt (**Web**-Plattform, Redirect `…/auth/redirect`)
- [ ] Client-ID + Tenant-ID notiert, **Client Secret** erzeugt
- [ ] Delegated Permissions `User.Read` + `Sites.Read.All` + `Sites.Manage.All` + **Admin-Consent**
- [ ] Projekt scaffolded (npm + TypeScript + Express + `@azure/msal-node`)
- [ ] `.env` befüllt, `.env` in `.gitignore`
- [ ] Alle Dateien angelegt: `authConfig.ts`, `authProvider.ts`, `server.ts`, `session.d.ts`, `routes/auth.ts`, `routes/app.ts`, `graph/sharePoint.ts`, `views/render.ts`
- [ ] `npx tsc` läuft **ohne Fehler** (alle Typen/Imports vorhanden)
- [ ] Anmeldung läuft lokal (`npm run dev`, `http://localhost:3000`)
- [ ] „Definition of Done“ (Kap. 11) komplett durchgeklickt: Site wählen, Liste + Eintrag anlegen/ändern/löschen
- [ ] Nach Azure deployt, App Settings gesetzt, **Prod-Redirect-URI** ergänzt
- [ ] Cloud-Login getestet, Log stream / App Insights geprüft
```
