# APL Outlook AI Assistant — Prototype v0.1.0

Read-only Outlook web add-in shell for validating sideloading and current-message access in Classic Outlook / Outlook on the web with an on-premises Exchange mailbox.

## Hosted prototype

- Site: https://shehrozeniazi41-rgb.github.io/apl-outlook-ai/
- Task pane: https://shehrozeniazi41-rgb.github.io/apl-outlook-ai/taskpane.html
- Manifest: https://shehrozeniazi41-rgb.github.io/apl-outlook-ai/APL-Outlook-AI-Assistant.xml

GitHub Pages hosting is public. This repository/site contains no secrets, credentials, mailbox data, or AI API keys. Do not add any.

## What it does

- Ribbon button **APL AI Assistant** on a read email.
- Reads only the currently open email through the Outlook JavaScript API after **Load email** is clicked.
- Local preview tools for summary, possible action items, reply drafting, and procurement field detection.
- Manifest requests **ReadItem** only.

## Limitations

- No AI model or backend is connected; preview logic uses simple local text rules.
- No mailbox-wide search, folders, calendar, tasks, persistence, sending, moving, deleting, categorizing, or modifying messages.
- Email content is not transmitted to an external AI service in this build. Office.js is loaded from Microsoft's official CDN.
- Do not use real confidential email content in a public AI service until APL data-handling requirements are known.

## Install for testing

1. Download `APL-Outlook-AI-Assistant.xml` from the hosted site.
2. In Outlook on the web: Options → General → Manage add-ins → `+` → Add from a file.
3. Select the manifest and confirm the permission is **Read item** / `ReadItem` only. Cancel if broader mailbox permission is requested.
4. Open a non-sensitive email in read mode, find **APL AI Assistant** in the ribbon, open the pane, and click **Load email**.
5. Verify subject/sender/body, then test Summarize, Extract action items, and Procurement review. These are local heuristic previews, not AI conclusions.

Exchange/organization policy can still block user sideloading. If installation fails, record the exact error; do not raise the permission level as a workaround.

## Deployment

GitHub Pages serves the static files from the `main` branch root. BMP icons are committed directly; `tools/generate_icons.py` retains the original PNG icon data for a future Actions-based deployment.
