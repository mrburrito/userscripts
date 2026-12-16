# Repository Guidelines

## Project Structure

- `userscripts/` contains standalone, installable `*.user.js` files. Keep real files here because Safari Userscripts skips symlinks. The scripts run directly from the checkout.
- `docs/` contains script guides and `docs/images/` contains screenshots and animations. For Outlook settings and feature behavior, see the [Outlook guide](docs/outlook-gmail.md).
- `tests/<script-name>/` contains script-specific tests. `tests/scaffold.test.cjs` covers the scaffolder. Update `templates/` and `tools/new-userscript.cjs` together when changing generated files.

## Setup and Development

- `nvm install` selects the Node.js version pinned in `.nvmrc`.
- `npm ci` installs the test dependencies. `npm run test:init` installs Playwright’s WebKit browser.
- `npm test` runs the regression suite. `node --check userscripts/outlook-gmail.user.js` checks the userscript’s syntax.
- `npm run new:script -- my-customization` creates an installable script, a matching guide, and a smoke test. Add the guide and script to **Included scripts** in the [README](README.md).

For a live check, select `userscripts/` in Safari Userscripts, enable the script on a matching site, and reload. See the README when configuring the extension.

## Coding and Testing

Follow `.editorconfig`. Use two spaces, UTF-8, LF line endings, and a final newline. Use lowercase, hyphenated filenames. Keep browser scripts in plain JavaScript and Node tooling and tests in CommonJS (`.cjs`). Scope `@match` to the intended HTTPS pages and increment `@version` when behavior changes.

Use Node’s test runner and Playwright WebKit. Name tests `*.test.cjs` and use synthetic pages and data. Add targeted regression coverage for fixes. For changes affecting Outlook’s DOM or layout, verify the relevant interaction in Safari as well.

## Commits and Pull Requests

Use Conventional Commits with a short, imperative subject. Choose a type such as `feat`, `fix`, `docs`, `test`, or `chore`, and add a scope when it helps locate the change. For example, `fix(outlook): stabilize folder visibility on hover`.

Describe the behavior change and verification in the pull request. Link related issues when available and include screenshots when they clarify a visual change. Replace private mailbox names and message contents with fictional data before capturing visuals.
