# Installing the Command Center natively in Zoho CRM

This folder is a ready-to-upload **Zoho CRM widget package**. Zoho hosts the
files itself, so the dashboard runs inside CRM with no external server —
everything (task calendar, quick actions, automations) talks to CRM through
the Embedded App SDK.

> The Teams Dialer is the one exception: it needs your own backend for
> Microsoft Graph calls. Set `TEAMS_BACKEND_URL` at the top of
> `app/logic.js` when you have one; the rest of the dashboard works without it.

## 1. Build the zip

Option A — plain zip (no extra tools):

```bash
cd widget
zip -r ../command-center-widget.zip .
```

Option B — Zoho's official CLI (validates the package too):

```bash
npm install -g zoho-extension-toolkit
cd widget
zet validate
zet pack        # zip appears in widget/dist/
```

## 2. Upload the widget to CRM

1. In Zoho CRM, open **Setup (gear icon) → Developer Space → Widgets**.
2. Click **Create New Widget** and fill in:
   - **Name**: `Command Center`
   - **Widget Type**: `Web Tab`
   - **Hosting**: `Zoho`
   - **File**: upload the zip you built
   - **Index Page**: `/app/dashboard.html`
3. Save.

## 3. Add it as a tab

1. Go to **Setup → Customization → Web Tabs → Create New Tab**.
2. Choose **Widget** as the source and pick `Command Center`.
3. Name the tab, choose which profiles see it, and save.

The dashboard now appears in your CRM's top navigation like any native module.

## Updating after changes

Edit `dashboard.html` / `logic.js` at the repo root, then:

```bash
npm install          # first time only
npm run build:widget # re-syncs this folder
```

Rebuild the zip and re-upload it from **Setup → Developer Space → Widgets →
Command Center → Edit**.
