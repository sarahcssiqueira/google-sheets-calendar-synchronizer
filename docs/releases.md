# Publishing a release

Merging this workflow runs CI. **Only pushing a new version tag starts publication.**
The workflow publishes on GitHub. It never pushes to Apps Script, updates a
spreadsheet or publishes to npm.

## Version and changelog rules

- Use [Semantic Versioning](https://semver.org/). During 0.x development,
  increment the minor version for new functionality or breaking changes and
  the patch version for compatible fixes. Explain breaking changes and upgrades.
- Use `vMAJOR.MINOR.PATCH` as the Git tag. Number previews from 1 with
  `-alpha.N`, `-beta.N` or `-rc.N`. Preview tags create GitHub prereleases and never become Latest.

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

## Publish from master

The Git tag sets the release version. No package edits or version-bump PR are
required. Verify CI and the [manual checks](build.md), then confirm the commit
you intend to publish.

```sh
git switch master
git pull --ff-only
git log -1 --oneline
```

Replace the example tag below with your chosen version. Push only that tag.

```sh
git tag -a v1.2.3 -m "Release v1.2.3"
git push origin refs/tags/v1.2.3
```

Watch **Actions → Release**. The tag must point to a commit in master history.
The workflow validates the tag, builds and tests the
standalone script, and verifies it matches the tracked copy. The release
includes installation instructions and the generated changelog. Only
`main.js` is uploaded as an installer. GitHub also provides source archives.

Verify the release flag and download link. Compare the downloaded script with
`main.js` at the tag.
For a transient failure, inspect the run and any draft release before retrying.
Never move a published tag or replace a published asset. Fix the problem in
a PR and issue a new version. To roll back an installation, restore the
previous script and its backed-up settings.
