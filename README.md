# Nagwa Session Builder

Tampermonkey userscripts for the Session Authoring Tool (content team).

| Script | What it does |
|---|---|
| `nagwa-session-builder.user.js` | Builds Final Revision sessions from the Google Sheet; v5 also adds new slides from a Google Slides deck |
| `nagwa-session-builder-bridge.user.js` | Companion: downloads the Google Slides deck with your Google login and talks to the open QMS tab (needed for the new-slides step only) |

## Install (once, per person)
1. Tampermonkey in Chrome, and enable **Allow User Scripts** for it (chrome://extensions → Tampermonkey → Details).
2. Open each link in Chrome and press **Install**:
   - `https://raw.githubusercontent.com/moazwahdan/nagwa-session-builder/main/nagwa-session-builder.user.js`
   - `https://raw.githubusercontent.com/moazwahdan/nagwa-session-builder/main/nagwa-session-builder-bridge.user.js`
3. Updates arrive by themselves (Tampermonkey checks about once a day; Dashboard → *Check for userscript updates* forces it).

## Use the new-slides step
1. Open `https://qms.nagwa.com/sections` in another tab (signed in) and let the table load.
2. Open the session in the tool, paste the Google Slides link in **New slides**, press **Dry run** first.
3. Deck convention: a slide with `{section en} Title` / `{section ar} العنوان` starts a section; text boxes start with `{en}` / `{ar}` / `{both}`; `{equation}` for equations; Alt text `en|ar|both` on tables; Alt text `<lang> <drive link> [note]` on images.

## Release (maintainer)
```bash
./sync.sh pull            # get the latest
./sync.sh push            # publish the newest scripts from ~/Downloads (the version must go up)
./sync.sh push ~/some/folder
./sync.sh status
```
`sync.sh` checks the syntax, sets `@updateURL` / `@downloadURL` to this repo and pushes.
