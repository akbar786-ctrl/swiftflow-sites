# Heavier

Personal gym tracker: last lift and the weight to beat, food and plate-photo calories, lined-up progress photos, imports from other apps.

- `index.html` page and styles, `parse.js` import parsers, `app.js` everything else. No build step.
- `node heavier/test.cjs` checks the parsers.
- Published as a private claude.ai artifact, which provides storage (`db`, `user`, `assets`) and Claude (`sample`). Opened anywhere else it saves to the browser only, without photos or plate scanning.
- Data is one document per month under the viewer's own private path. Keep the field names in `app.js` stable: saved logs depend on them.
