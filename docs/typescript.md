# Type checking Apps Script

Use Node.js 22 and npm from the repository root.

```sh
npm ci
npm run typecheck
npm run refresh
npm test
npm run test:build
```

Edit `src/main.ts` for behavior or configuration defaults. Keep the shared
types in `src/context.ts` and the public menu contract in `src/callbacks.ts`.
The checker uses strict mode and Apps Script declarations. Node globals are
available only to tests and tooling. Validate values from Sheets and Calendar
at runtime even when the API declarations are more permissive.

`npm run refresh` overwrites the tracked `main.js` with the generated script.
Commit it alongside any source changes. Users still paste only `main.js`
into the Apps Script editor and configure their own copy.

Follow the [build and compatibility checks](build.md) before merging.
