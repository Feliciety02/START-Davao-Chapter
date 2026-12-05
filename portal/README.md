# START portal React migration

The candidate is built with React, TypeScript, and Vite and embedded in `apps-script/Web_App_React.html` for Google Apps Script HTML Service. `doGet?ui=react` serves it; the normal URL continues to serve the existing `Web_App.html`. No production deployment is part of this branch.

## Migration status

| Area | Candidate implementation |
| --- | --- |
| Google Apps Script requests | A typed, allowlisted browser adapter in `src/api.ts` covers all 28 RPCs used by the portal. Existing UI calls pass through it in the React candidate. The legacy page keeps its original request path. |
| Desktop and phone navigation | React components own the destination buttons, labels, active state, and clicks. Existing role rules still decide which destinations are available. |
| RR role switch | A React control switches between RR, Campus Lead, and Member practice views. The existing server function still authorizes and supplies each preview. |
| Ranks | A React screen renders the podium, school standings, low membership guidance, and check-in action from the real backend payload. |
| Rewards | A React dialog loads the catalog and requests rewards through the typed adapter. It handles loading, errors, confirmation, and the updated XP balance. The backend still reserves and approves XP. |
| Calendar and RR events | A React screen handles the agenda, month and day selection, calendar links, and the RR event table. A React form adds, edits, and removes events through the existing server functions. Server validation and RR authorization remain authoritative. |
| Me | A React screen renders profile, roles, XP, badges, links, and account actions. A React password dialog validates input and rotates the local session token after a successful server change. |
| RR Diagnostics and Settings | React screens show tracker checks and request timings, refresh checks, and edit settings with loading and error feedback. The existing backend still validates roles and values. |
| RR Outreach | A React form records contacts and shows the recent contact table. The backend continues to validate schools, channels, outcomes, and the RR session. |
| Scholar Home | A React screen shows check-in status, the weekly strip, brain break, XP recap, goal, upcoming events, and recent check-ins. Existing check-in and game actions remain connected. |
| RR Schools | A React table and form add and edit school records, with an explicit confirmation when renaming linked records. The region list action also uses the typed adapter. Backend validation and locking remain in place. |
| RR Overview | A React screen shows region totals, attention items, help requests, Campus Lead activity, rewards, the weekly check-in chart, and quick actions. Confirmation and in-flight guards protect reminder and reward actions. |
| RR Scholars | A React screen manages data quality, join requests, auto-approve, roster search and filters, account edits, suspension and reactivation, and paged decision history. Server validation and RR authorization remain authoritative. |
| Campus Lead | A React screen shows multiple schools, check-in status, weekly rates, to-dos, member contact, join checks, attendance, and notes. Its actions retain the existing server call and the RR practice mode, where no Lead writes occur. |
| Journey | A React screen renders level progress, the day map, day details, catch-up confirmation, rewards entry, and postcards through the typed adapter. The points explanation is a React dialog. |
| Sign-in and registration | A React flow handles email-first sign-in, first-time password setup, reset codes, registration, pending and declined states, and status checks after uncertain registration responses. The existing Apps Script server remains authoritative. |
| Weekly check-in | A React dialog handles the current server question set, including the mood face and slider, event tickets, consent, submit, offline answer storage, RR practice mode, and success state. The older weekly mini-game renderer remains as a fallback if a future backend sends a `mini` question. |
| Daily brain breaks | React handles scramble, odd one out, number pattern, and memory pairs, including server-checked answers, round deadlines, catch-up, skip, RR practice, final saves, retries, and result display. Memory-pair requests carry an idempotency key so a lost reply cannot count the same move twice. |
| Modal accessibility | The check-in, daily game, and points dialogs place keyboard focus inside the dialog, keep Tab navigation there, and support Escape. They prevent closing while a check-in submission or game request is in flight. |
| Compatibility shell | The candidate still uses the existing Apps Script HTML shell for boot, session and snapshot handling, role routing, and fallback rendering. The default page remains independent. |

The current user-facing screens and workflows have React implementations, but the candidate still depends on the legacy bootstrap and includes redundant legacy renderers. That code must be separated and retired after the candidate has passed live integration testing. Keep the `?ui=react` gate until that work is finished. The build minifies the compatibility script and CSS without changing the default portal source; the generated candidate is about 709 KiB and still includes both React and legacy JavaScript.

## Build and local checks

From the repository root:

```powershell
npm ci --prefix portal
npm --prefix portal run check
node --test apps-script/tests/*.test.cjs
npm --prefix portal run browser:smoke
```

The browser smoke test uses installed Microsoft Edge on Windows. Set `START_EDGE_PATH` to another Chromium executable if needed. It exercises email validation, sign-in, setup, reset, registration and uncertain registration status, React navigation and RR role switching, Overview attention and reward decisions, reminder and reset actions, Scholars search, edit validation, reactivation, join approval, history and auto-approve, Campus Lead to-dos, contact, join checks, attendance, notes, school switching and practice mode, Home, Journey map and postcards, Calendar, RR event add and delete, Schools add and rename, Diagnostics, Settings, Outreach, Me, both sign-out paths, Ranks, a reward request, weekly check-in submission, offline storage, and viewport overflow with a simulated Apps Script bridge. Daily flow tests cover all four game types, skip, practice, catch-up, timeout, memory reply loss, final-save retry, and the points dialog. It also signs in, navigates, checks in, and signs out through the original default page at desktop and phone widths. It does not write to Google Sheets. `npm run check` embeds the Vite IIFE into the candidate HTML; `react_build.test.cjs` fails if that generated file is stale.

## Live release and rollback

The live Apps Script project has changes beyond the repository's recorded deployed base. Obtain the current Script ID and authorized project access, pull the project, review and merge that drift, and stage the complete source using `scripts/sync-apps-script.ps1`. Follow `apps-script/RELEASE.md` for versioned deployment. Do not push or alter Sheets data without the owner's explicit approval.

After an approved deployment, compare the normal URL and `?ui=react` on real phones and desktops for every role. Test registration and email delivery, sign-in and session expiry, check-ins, Journey games, rewards, Lead and RR writes, calendars, offline app behavior, keyboard use, and weak connections. The local browser mock proves only the tested UI paths. Roll back the candidate immediately by removing `?ui=react` from the URL; the default portal remains available. If the published Apps Script version itself causes a problem, redeploy the previous version using the existing deployment ID.
