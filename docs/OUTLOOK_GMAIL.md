# Set up a Gmail-like view in Outlook on the web

Use Outlook’s appearance settings for a dark interface, light messages, and a full-width reading view inspired by Gmail’s Terminal theme. The [Outlook Web Gmail tweaks userscript](../scripts/outlook-gmail.user.js) bolds unread folder names and uses the active Outlook theme’s accent color in dark mode.

## Configure Outlook

### Appearance

Open **Settings → General → Appearance**. Under **Dark mode**, select **Dark**, then select **Save**. [Microsoft’s dark mode guide](https://support.microsoft.com/en-us/outlook/dark-mode-in-outlook-com-and-outlook-on-the-web)

### View ribbon

1. Open the **View** tab and select **Light Reading Pane**. Outlook keeps the interface dark and renders messages with a light background and readable text. When light reading is active, the button reads **Dark Reading Pane** because it switches the pane back to dark. If your ribbon lacks the control, use **Turn on the lights** on an open message. [Microsoft’s guide to reading messages in dark mode](https://support.microsoft.com/en-us/outlook/mail/dark-mode-in-outlook)

   ![Outlook View ribbon with Dark Reading Pane showing that light reading is active](images/outlook-view-ribbon.png)

2. Select **Messages → Message preview → Inline** to show the preview snippet on the same row as the subject.

   ![Outlook Message preview menu with Inline selected](images/outlook-inline-preview.png)

3. Select **Layout → Reading pane → Fill screen** so opening a message uses the available reading area. If the ribbon menu is collapsed or arranged differently, check **Settings → Mail → Layout → Reading pane**. Available options can vary by Outlook account and layout. [Microsoft’s guide to mailbox layout](https://support.microsoft.com/en-us/outlook/change-the-look-of-your-mailbox-in-outlook-com-and-outlook-on-the-web)

   ![Outlook Reading pane menu with Fill screen selected](images/outlook-fill-screen.png)

### Message List

Open **Settings → Mail → Message List** and choose the options you prefer. Select **Save** if prompted.

- **Focused Inbox.** Clear **Sort messages into Focused and Other** to use one inbox list. [Microsoft’s Focused Inbox guide](https://support.microsoft.com/en-us/outlook/mail/focused-inbox-for-outlook)
- **Message organization.** Group messages by conversation to keep replies together as threads. You can also use **View → Messages → Conversations**. [Microsoft’s guide to conversation view](https://support.microsoft.com/en-us/outlook/training/organize-email-with-outlook-on-the-web)
- Turn off **Show attachment previews** for a more compact message list.
- Turn off **Show date headers** to remove headings such as **Today** and **Yesterday**.

### Gmail keyboard shortcuts

For Gmail keyboard shortcuts, open **Settings → General → Accessibility**. Under **Keyboard shortcuts**, select **Gmail**, then select **Save**. Press `Shift`+`?` in Outlook to see the available shortcuts. [Microsoft’s keyboard shortcuts guide](https://support.microsoft.com/en-us/accessibility/outlook/keyboard-shortcuts-for-outlook)

## Install the Outlook userscript

Follow the [Safari Userscripts setup](../README.md#set-up-safari-on-macos) and keep `outlook-gmail.user.js` directly in `scripts/`. Open Outlook on the web, confirm **Outlook Web Gmail tweaks** is enabled in the Userscripts popup, and reload the page.

The script softens the dividers between messages and hides the **From**, **Subject**, and **Received** column headers by default. To show them, open the sort menu above the message list, usually labeled **By Date**, and check **Column Headers** under **Show**. The script remembers your choice in your browser. Read senders and subjects use the gray from Outlook’s unread previews when available, with a heavier font weight. Read previews stay more muted, and unread senders and subjects use Outlook’s theme accent. The list uses a white background in light mode and a near-black background in dark mode, with a subtle tint on unread rows in both themes.

The script bolds unread folders and collapsed parents with unread descendants. It can highlight a collapsed parent on first load when Outlook’s local folder cache contains a matching record. If the cache is unavailable or a folder can’t be matched, expand that branch once so the script can learn its current unread state. The script currently recognizes English Outlook folder and column labels.

### Folder visibility

Right-click a folder and open **Visibility** below **Change folder count** to choose **Show**, **Show if Unread**, or **Hide**. Outlook Web Gmail tweaks saves the preference in this browser. Subfolders inherit their parent’s setting until you choose a different one. Select **Use parent setting** to restore inheritance.

- **Show** keeps the branch visible.
- **Show if Unread** shows the branch when the folder or any descendant has unread mail.
- **Hide** keeps the branch out of the folder list unless a descendant qualifies to be shown. For example, an unread subfolder set to **Show if Unread** brings its hidden parent back into the list.

Visible parents show all their children when expanded. **More** opens hidden branches in a separate section below the main folder list. **Less** collapses that section. Folders that qualify through **Show if Unread** appear in their normal positions in the main list.
