# Apps Script checks

GitHub Actions checks pull requests and pushes to `master`. To reproduce
the checks locally, run these commands from the repository root with Node.js 22.

```sh
npm ci
npm run typecheck
npm run test:build
```

The build tests use simulated Google services. After the TypeScript migration,
they also compare the generated script with the tracked copy. Run
`npm run refresh` and review the diff if the copy is stale. CI requires no
Google credentials and publishes no artifacts or releases.
