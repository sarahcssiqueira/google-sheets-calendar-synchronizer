# Type checking Apps Script

Use Node.js 22 and npm from the repository root.

```sh
npm ci
npm run typecheck
npm test
```

TypeScript checks files under `src/` in strict mode. It infers types from
`main.js` so the contract in `src/context.ts` can check the result of
`syncContext_()`. Existing JavaScript is not yet checked line by line.
The Apps Script project loads Google service declarations and excludes the
Node test environment. The tests exercise the script with simulated services.

The type checker emits no files. Keep using `main.js` for manual installation.
Do not paste development dependencies, tests or type declarations into Apps Script.
