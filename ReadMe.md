<img width="1672" height="941" alt="WSadder" src="https://github.com/user-attachments/assets/aa3964b9-83c8-4441-9320-44c6aef7457f" />

# WSadder

WSadder helps event organizers onboard consenting participants into a WhatsApp group using an Excel workbook. It previews the list offline, asks the organizer to confirm the exact group before a live run, and updates the source workbook and a separate results copy.

Project by [Lay Yang (DKLY)](https://www.dkly.net/projects/6). WSadder uses unofficial WhatsApp Web automation. It is not affiliated with WhatsApp or Meta.

## Install

Use Node.js 22.22.2 or newer in the 22.x series, 24.15.0 or newer in the 24.x series, or 26.x. Use the bundled npm or a compatible npm version listed in `package.json`. Install from the lockfile:

```bash
npm ci
npm run check:install
```

Keep dev dependencies and install scripts enabled. `patch-package` applies the QR login compatibility patch during installation. The install check requires Git on `PATH`. Puppeteer downloads the browser it needs for WhatsApp. On CI or a machine that only needs preview and tests, set `PUPPETEER_SKIP_DOWNLOAD=true` for `npm ci`.

On Linux, Chromium needs its system libraries and a working sandbox. WSadder keeps the sandbox enabled. The install check verifies the local packages and patch without launching a browser. Retire the patch only after an unpatched version passes fresh QR login, saved-session startup, and group discovery. Review SheetJS advisories before upgrading or accepting workbooks from a new source. Use workbooks you trust.

## Prepare and preview an event

Use an `.xlsx` workbook with headers in row 1. The default headers are:

| Header | Purpose |
| --- | --- |
| `Name` | Participant name used in a personalized invite |
| `Phone` | WhatsApp phone number |
| `Allow WhatsApp Add` | Permission to add the participant directly to the group |
| `Allow WhatsApp Invite` | Optional. Permission to send a group invitation by direct message without trying to add |

Use a literal `yes`, `true`, or `1` to record consent. A formula, blank cell, or missing consent column grants no permission. Store phone numbers as text so Excel preserves leading zeros. Formula-generated phone numbers are skipped because Excel's cached value may be stale. WSadder accepts `+` and `00` international prefixes. Set the default country calling code for local numbers, for example `60`, `SG`, or `Singapore`. If several rows resolve to the same phone, the first row is used and the others are reported as duplicates.

```bash
npm run setup
npm run preview
```

Setup saves the workbook, sheet, column mapping, and event settings locally. Preview reports eligible, invalid, missing, and duplicate rows. It also counts consent for each action and shows masked examples. Preview does not start WhatsApp, check registration or membership, or write to the workbook, settings, or run log. `npm start` opens the same preview when the profile has `"dryRun": true`, the default.

## Choose a group and start a live run

```bash
npm run list-groups
npm start -- --live
```

Scan the startup QR from **WhatsApp > Linked devices > Link a device** when prompted. In the group picker, type a filter, select a numbered result, or use `n` and `p` to page. Same-name groups display separate IDs. Press Enter to cancel the selection. You can choose a group in `list-groups` or when a live run has no verified group.

Live runs require an interactive terminal. Review the account, exact group ID, workbook, sheet, and contact actions. Type `YES` only if they match the event you intend to run. Setup, listing groups, or cancelling the confirmation does not contact participants.

If your profile has `"dryRun": false` but no valid row permits a direct add, plain `npm start` in a terminal only opens WhatsApp and lists groups without changing your selection. A valid saved session skips the QR prompt. An explicit `npm start -- --live` with no eligible consent stops before WhatsApp opens.

Set the default contact mode with `contactMode` in your settings, or override it for one run with `--mode`.

| Mode | What it does |
| --- | --- |
| `fallback` | Default. Try a direct add first. If WhatsApp refuses because the person's privacy settings allow only private invitations (code 403 or 417), send them a DM with the group invite link. |
| `add` | Try direct adds only. Never send a DM. |
| `invite-only` | Send DM invitations only to rows with invite consent, without trying to add. |

In `fallback` mode, a row with `yes` in either `Allow WhatsApp Add` or `Allow WhatsApp Invite` can receive the invite DM. Use invitations only for people who agreed to join the group. WSadder stops on rate limits and when WhatsApp gives no answer for a contact. Other refusals are recorded as `not added` and the run continues.

During a live run, WSadder prints one line per row as it is processed, with the row number, name, masked phone, and result:

```text
[1/100] Row 2 Asha (***0101): added
[2/100] Row 3 Ravi (***0102): could not be added directly, sending an invite
[2/100] Row 3 Ravi (***0102): invited
```

An invitation run shows a sample message with a placeholder instead of the real invite link. Customize `inviteMessage` in the local profile JSON. Supported placeholders are `{name}`, `{eventName}`, `{eventDate}`, and `{link}`. Include `{link}`. Fill in the event name and date if referenced.

## Recover a run and review results

Each live run records a run ID. WSadder updates the `WhatsApp Add Status` column on the selected sheet in the source workbook as each row finishes. Rows marked `not attempted` in the run keep their previous status in the source. Close the workbook in Excel during a run. If the file changes while WSadder runs, WSadder prints a warning, leaves the file alone, and keeps processing contacts.

Press Ctrl+C to stop a live run early. WSadder finishes the contact in progress, saves its status, and then stops before the next contact. Press Ctrl+C again to quit at once. Continue a stopped run with `npm run resume -- RUN_ID`.

WSadder also saves a new `.xlsx` file in the run directory when the run ends. The copy shows all outcomes for that run and may omit Excel objects such as charts, drawings, or tables. If WSadder cannot update the source workbook, use the path printed after `Results workbook:` to find the copy.

```bash
npm run history
npm run follow-up -- RUN_ID
npm run resume -- RUN_ID
```

History shows counts for local runs. Follow-up exports a JSON list of worksheet row numbers, statuses, and reasons. Use `--output PATH` for a new location. It never overwrites a file or contacts people. A legacy `add_log.json` is listed as summary counts and is not modified.

Resume requires the same workbook, profile mapping, WhatsApp account, and group ID. Status updates written by that run do not prevent resume. Review the run before confirming the remaining actions. WSadder skips recorded outcomes and marks a contact **needs review** when WhatsApp may have accepted an action before WSadder could record the result. It does not retry that contact automatically. If you edit the workbook, start a new run with `npm start` instead. A new run for the same account and group skips contacts an earlier run already added, invited, or marked **needs review**, and retries contacts that were refused. Earlier runs are only visible in the same storage directory, so keep using one directory per event. Verify uncertain outcomes in WhatsApp before contacting those people again.

## Reuse settings with local profiles

```bash
npm run setup -- --profile spring-workshop
npm run list-groups -- --profile spring-workshop
npm run preview -- --profile spring-workshop
npm run profiles
```

Each profile has its own workbook mapping, event settings, template, and group ID. Commands without `--profile` use `default`. Profile names use letters, numbers, underscores, and hyphens. Resume uses the originating profile.

Settings and run records live in `.wsadder/` by default. Set `WSADDER_HOME` to put them in another private local directory. Avoid sharing, syncing, or committing workbooks, session directories, or run results. Review and delete old run directories when no longer needed. Keep journals for runs you might resume, and verify uncertain results before discarding their records.

If you have a legacy `config.json`, keep a local copy before updating. WSadder reads it when there is no local default profile. To copy its settings without overwriting an existing profile:

```bash
node index.js --migrate-config
```

With the default storage location, WSadder reuses an existing `.wwebjs_auth/` session. New sessions are saved under the chosen storage directory in `auth/`. A startup timeout does not mean the saved login is broken. Check that WhatsApp Web opens and the network is stable before trying again.

## Verify changes offline

```bash
npm run check:install
npm test
```

The tests use synthetic workbooks and fake WhatsApp responses. For a manual compatibility check, use an approved test account to verify fresh QR login, saved-session startup, group listing, and disconnect handling. No participant adds or messages are needed for that check.
