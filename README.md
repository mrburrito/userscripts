# Userscripts

Website customizations for Safari's [Userscripts extension](https://apps.apple.com/us/app/userscripts/id1463298887). Scripts are plain JavaScript files with userscript metadata; no build step or package installation is required.

## Set up Safari on macOS

1. Install Userscripts from the link above.
2. Enable it in **Safari > Settings > Extensions** and allow access to the websites you want to customize.
3. Close any Userscripts editor tabs and extension popups, then open the Userscripts macOS app and use **Set Userscripts Directory** to select this repository's `userscripts/` folder.
4. Add scripts to that folder, visit a matching website, and check Safari's Userscripts popup to enable the script and script injection. Reload the page after changes.

_Note: Safari Userscripts does not yet support symbolic links (softlinks). Place the actual `.user.js` files in the selected `userscripts/` directory._

Templates live outside `userscripts/` so examples do not appear as installed scripts. Once configured, changes to files in `userscripts/` are reflected in the extension without copying or bundling. Edits, renames, and deletions made through the extension also affect these files, so review `git diff` before committing.

On iPhone or iPad, select a folder accessible through Files in the Userscripts app, place the desired `.user.js` files there, and enable the extension and website permissions in Safari. A Mac checkout is not automatically available on other devices. See the [official setup and directory documentation](https://github.com/quoid/userscripts#usage) for syncing options.

## Included scripts

- [Outlook Web Gmail tweaks](userscripts/outlook-gmail.user.js) brings a Gmail Terminal-inspired layout to Outlook on the web in light and dark mode. It styles read and unread messages, highlights unread folders and collapsed parents, and adds folder visibility and a column header toggle. The [Outlook setup and feature guide](docs/outlook-gmail.md) covers the matching Outlook settings and how to use each feature.

## Add a script

From the repository root, choose a lowercase name with letters, numbers, and hyphens.

```sh
npm run new:script -- my-customization
```

This creates `userscripts/my-customization.user.js`, `docs/my-customization.md`, and `tests/my-customization/smoke.test.cjs`. The command leaves existing files intact.

Then customize the generated files:

- Give it a unique `@name` and a meaningful `@description`.
- Replace the example `@match` with the specific HTTPS website and paths it should run on. Add multiple `@match` lines when needed.
- Add the customization inside the function. `document-end` runs after the initial HTML has been parsed; applications that render later may need a `MutationObserver`.
- Keep `@grant none` for ordinary DOM changes. If using extension APIs, declare the required grants and check the [Userscripts API documentation](https://github.com/quoid/userscripts#api); APIs differ between managers. Userscripts requires the content context for its `GM` APIs.
- Increment `@version` when behavior changes.
- Update the guide and test to describe the script’s behavior, then add a link under **Included scripts**.

Keep the standalone `.user.js` files directly in `userscripts/`, the directory selected in Safari Userscripts. Put guides in `docs/` and group tests under `tests/<script-name>/`. A checkout contains the installable files without a build step or symlinks.

To check syntax if Node.js is installed:

```sh
node --check userscripts/my-customization.user.js
```

Test on the matching website in Safari, including a reload and any relevant navigation within the app.

## Run regression tests

The test suite uses WebKit and synthetic pages. Outlook tests use fictional folders and a local browser database without opening a real mailbox. Use Node.js 26 for development. If you use nvm, run `nvm install` to select the version in `.nvmrc`.

```sh
npm ci
npx playwright-core install webkit
npm test
```

## Other browsers

The **Userscripts** extension itself is for Safari on macOS, iOS, and iPadOS. Other browsers use separate userscript managers:

| Browser | Managers |
| --- | --- |
| Safari | [Userscripts](https://github.com/quoid/userscripts), [Tampermonkey](https://www.tampermonkey.net/) |
| Chrome, Edge, Firefox | [Tampermonkey](https://www.tampermonkey.net/), [Violentmonkey](https://violentmonkey.github.io/) |

The template uses standard userscript metadata and browser DOM APIs as a portable starting point. Install individual `.user.js` files through the other manager; do not assume it shares Safari's directory setup. Each script still needs testing in its target browsers, particularly if it uses manager-specific APIs or injection settings.

