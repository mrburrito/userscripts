# Userscripts

Website customizations for Safari's [Userscripts extension](https://apps.apple.com/us/app/userscripts/id1463298887). Scripts are plain JavaScript files with userscript metadata; no build step or package installation is required.

## Set up Safari on macOS

1. Install Userscripts from the link above.
2. Enable it in **Safari > Settings > Extensions** and allow access to the websites you want to customize.
3. Close any Userscripts editor tabs and extension popups, then open the Userscripts macOS app and use **Set Userscripts Directory** to select this repository's `scripts/` folder.
4. Add scripts to that folder, visit a matching website, and check Safari's Userscripts popup to enable the script and script injection. Reload the page after changes.

The folder starts empty. Templates live outside it so examples do not appear as installed scripts. Once configured, edits to files in `scripts/` are edits to the extension's script files; no copying or bundling is needed. Edits, renames, and deletions made through the extension also affect these files, so review `git diff` before committing.

On iPhone or iPad, select a folder accessible through Files in the Userscripts app, place the desired `.user.js` files there, and enable the extension and website permissions in Safari. A Mac checkout is not automatically available on other devices. See the [official setup and directory documentation](https://github.com/quoid/userscripts#usage) for syncing options.

## Outlook Web Gmail tweaks

[Outlook Web Gmail tweaks](scripts/outlook-gmail.user.js) bolds unread folders. Dark Outlook adds a muted green accent to unread folder names, inspired by Gmail’s Terminal theme.

For a dark Outlook interface with light messages, turn on Dark mode in Outlook and select **View → Light Reading Pane** if your ribbon offers it. Outlook handles the message background and text colors together. You can also use **Turn on the lights** on an open message. [Microsoft’s dark mode guide](https://support.microsoft.com/en-us/outlook/mail/dark-mode-in-outlook)

Collapsed folders can highlight on first load using Outlook’s local folder cache. The script reads the cache while the tab is visible and uses rendered unread counts when Outlook exposes them. If the cache is unavailable or a folder can’t be matched, the script uses the last unread state it saw in that branch. Folder count detection currently uses Outlook’s English labels.

## Add a script

Copy the template into the installed scripts directory:

```sh
cp templates/example.user.js scripts/my-customization.user.js
```

Then edit the new file:

- Give it a unique `@name` and a meaningful `@description`.
- Replace the example `@match` with the specific HTTPS website and paths it should run on. Add multiple `@match` lines when needed.
- Add the customization inside the function. `document-end` runs after the initial HTML has been parsed; applications that render later may need a `MutationObserver`.
- Keep `@grant none` for ordinary DOM changes. If using extension APIs, declare the required grants and check the [Userscripts API documentation](https://github.com/quoid/userscripts#api); APIs differ between managers. Userscripts requires the content context for its `GM` APIs.
- Increment `@version` when behavior changes.

Keep directly loaded `.user.js` files at the top level of `scripts/`. Keep documentation, templates, and development tools outside that directory. Scripts must run as standalone browser JavaScript; package imports and TypeScript need to be bundled or compiled first. Userscripts' `@require` supports remote URLs, not local file imports.

To check syntax if Node.js is installed:

```sh
node --check scripts/my-customization.user.js
```

Test on the matching website in Safari, including a reload and any relevant navigation within the app.

## Other browsers

The **Userscripts** extension itself is for Safari on macOS, iOS, and iPadOS. Other browsers use separate userscript managers:

| Browser | Managers |
| --- | --- |
| Safari | [Userscripts](https://github.com/quoid/userscripts), [Tampermonkey](https://www.tampermonkey.net/) |
| Chrome, Edge, Firefox | [Tampermonkey](https://www.tampermonkey.net/), [Violentmonkey](https://violentmonkey.github.io/) |

The template uses standard userscript metadata and browser DOM APIs as a portable starting point. Install individual `.user.js` files through the other manager; do not assume it shares Safari's directory setup. Each script still needs testing in its target browsers, particularly if it uses manager-specific APIs or injection settings.

