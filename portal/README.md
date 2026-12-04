# React portal candidate

This is a reversible React + TypeScript + Vite build for the Apps Script portal. The generated `apps-script/Web_App_React.html` is served only when the web-app URL includes `?ui=react`; the normal URL continues to serve `Web_App.html`.

The React root currently renders the existing portal markup so sign-in, roles, events, games, and administrative actions keep their established event wiring and `google.script.run` calls. The screen templates and most page state are still in `Web_App.html`. Moving those into typed React components is the next migration phase; this candidate is a compatibility bridge, not a completed component rewrite.

## Build and check

From the repository root:

```powershell
npm ci --prefix portal
npm --prefix portal run check
node --test apps-script/tests/*.test.cjs
```

The build embeds the React bundle in `Web_App_React.html`. The build test checks that the candidate contains the current legacy source. Run the build after changing `Web_App.html` or `portal/src/`.

Before making React the default, compare the normal URL and `?ui=react` on a real phone and desktop, including registration, sign-in, check-in, Journey games, rewards, Lead and RR actions, offline behavior, keyboard use, and load time on a weak connection. The local tests and static browser preview do not cover live Google Sheets behavior or response time.
