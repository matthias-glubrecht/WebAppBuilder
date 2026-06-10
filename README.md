# Azure-Web-App mit delegiertem SharePoint-Zugriff (TypeScript / Node.js)

Lernunterlage zum **Selberbauen** einer Azure-Webanwendung, die sich am angemeldeten
Benutzer orientiert (*delegated permissions*) und in einer **SharePoint-Liste** arbeitet:
Site auswählen, Liste anlegen, Einträge anlegen / bearbeiten / löschen.

Sprache **TypeScript**, Laufzeit **Node.js**, Zugriff über **Microsoft Graph**, Anmeldung
über **MSAL Node** (Confidential Client, OAuth2 Auth-Code-Flow + PKCE), Hosting in **Azure
App Service**.

Diese Unterlage liefert **nur die Anleitung** — die App selbst baut ihr anhand der Schritte.

## Inhalt

| Datei | Zweck |
|---|---|
| [`anleitung.md`](anleitung.md) | **Die Anleitung zum Mitmachen.** Voraussetzungen → Scaffolding → Auth → CRUD → Deploy → Debug, mit den nötigen Code-Snippets. Von oben nach unten folgen. |
| [`debuggen-fuer-einsteiger.md`](debuggen-fuer-einsteiger.md) | **Debuggen für Einsteiger.** Server-Code in VS Code debuggen, Klick für Klick — für alle, die bisher nur Browser-DevTools kennen. |
| [`build-slides.py`](build-slides.py) | Reproduzierbarer Generator für die Vortragsfolien (python-pptx). |
| `slides.pptx` | Das generierte Foliendeck (23 Folien, aus `build-slides.py`). |

## Folien neu bauen

```powershell
pip install python-pptx          # einmalig
python build-slides.py           # erzeugt slides.pptx
python build-slides.py -o slides.new.pptx   # falls slides.pptx in PowerPoint geöffnet/gesperrt ist
```

## Einordnung im Workshop

Diese Einheit ist der **delegated**-Gegenpol zu den app-only-Beispielen des Workshops:

| Unterlage | Wer „handelt"? | Auth | Use-Case |
|---|---|---|---|
| **Diese hier** | der **angemeldete Benutzer** | MSAL Node, Auth-Code-Flow + PKCE, Client Secret | interaktive Web-App, SP-Liste bearbeiten |
| `praesentation-azure-function-from-scratch/` | die **App selbst** (app-only) | Managed Identity (kein Secret) | Hintergrund-Function |
| `demo-spa/` | der **angemeldete Benutzer** | MSAL.js im Browser (Public Client, kein Secret) | reine Browser-SPA, Sites lesen |

Was sich nicht ändert: die Muster (Identität, Token, least-privilege-Zugriff) gelten
unabhängig von Sprache und Hosting. Der Unterschied zu SPFx liegt im Werkzeug — kein Yeoman,
kein gulp, sondern npm + TypeScript + Express + MSAL Node, und ihr betreibt den Host selbst.
