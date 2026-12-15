# Publishing a release

Merging this workflow runs CI. **Only pushing a new version tag starts publication.**
The workflow publishes on GitHub. It never pushes to Apps Script, updates a
spreadsheet or publishes to npm.

## Version and changelog rules

- Use [Semantic Versioning](https://semver.org/). During 0.x development,
  increment the minor version for new functionality or breaking changes and
  the patch version for compatible fixes. Explain breaking changes and upgrades.
- Use `MAJOR.MINOR.PATCH` in package.json. Number previews from 1 with
  `-alpha.N`, `-beta.N` or `-rc.N`. Prefix the corresponding Git tag with
  `v`. Preview tags create GitHub prereleases and never become Latest.

### Automatic changelog

Give each PR a descriptive title and apply a relevant label before merging.
When you push a tag, GitHub generates the changelog from merged PRs using
[the category rules](../.github/release.yml). The workflow renders that
tag’s CHANGELOG.md into the release body. [GitHub Releases](https://github.com/sarahcssiqueira/google-sheets-calendar-synchronizer/releases)
keeps the history. There is no manual changelog file to update or commit.

| PR label | Section |
| --- | --- |
| `breaking-change` | Breaking changes |
| `enhancement` | Features |
| `bug` | Fixes |
| `documentation` | Documentation |
| `testing`, `refactor`, `configuration`, `dependencies` | Development and testing |
| Other or missing labels | Other changes |

Include upgrade steps and limitations in the README. The download and
installation links above each generated changelog point to the tagged version.

## Prepare a version in a separate PR

The project can build and run CI without a package version. Publication
requires a version in package.json matching the tag. When ready, choose a
version, set `VERSION` to that number without the leading `v`, and start
from an updated master.

```sh
git switch master
git pull --ff-only
git switch -c "release/${VERSION:?Set VERSION first}"
npm ci
npm version "$VERSION" --no-git-tag-version
npm run refresh
npm run typecheck
npm run test:build
```

Review package.json, package-lock.json and any generated changes. Verify the
[manual checks](build.md) on a disposable spreadsheet. Open a PR and wait for
passing CI. Merge the version changes only after review.

## Publish after merging

From a clean checkout, inspect the reviewed merge commit on master and its
package version. If master has advanced, use the reviewed commit explicitly.
The maintainer creates and pushes only the intended tag.

```sh
git switch master
git pull --ff-only
git log -1 --oneline
node -p 'require("./package.json").version'
```

After confirming the commit, set `VERSION` to that exact package version.

```sh
git tag -a "v${VERSION:?Set VERSION first}" -m "Release v$VERSION"
git push origin "refs/tags/v${VERSION:?Set VERSION first}"
```

Watch **Actions → Release**. The tag must point to a commit in master history.
The workflow checks the package version, builds and tests the
standalone script, and verifies it matches the tracked copy. The release
includes installation instructions and the generated changelog. Only
`main.js` is uploaded as an installer. GitHub also provides source archives.

Verify the release flag and download link. Compare the downloaded script with
`main.js` at the tag.
For a transient failure, inspect the run and any draft release before retrying.
Never move a published tag or replace a published asset. Fix the problem in
a PR and issue a new version. To roll back an installation, restore the
previous script and its backed-up settings.
