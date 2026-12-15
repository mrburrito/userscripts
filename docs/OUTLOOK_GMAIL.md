# Set up a Gmail-like view in Outlook on the web

Use Outlook’s appearance settings for a dark interface, light messages, and a full-width reading view inspired by Gmail’s Terminal theme. The [Outlook Web Gmail tweaks userscript](../scripts/outlook-gmail.user.js) bolds unread folder names and uses the active Outlook theme’s accent color in dark mode.

## Set the appearance and layout

1. Open **Settings → General → Appearance**. Under **Dark mode**, select **Dark**, then select **Save**. [Microsoft’s dark mode guide](https://support.microsoft.com/en-us/outlook/dark-mode-in-outlook-com-and-outlook-on-the-web)
2. Open the **View** tab and select **Light Reading Pane**. Outlook keeps the interface dark and renders messages with a light background and readable text. When light reading is active, the button reads **Dark Reading Pane** because it switches the pane back to dark. If your ribbon lacks the control, use **Turn on the lights** on an open message. [Microsoft’s guide to reading messages in dark mode](https://support.microsoft.com/en-us/outlook/mail/dark-mode-in-outlook)

   ![Outlook View ribbon with Dark Reading Pane showing that light reading is active](images/outlook-view-ribbon.png)

3. Select **View → Messages → Message preview → Inline** to show the preview snippet on the same row as the subject.

   ![Outlook Message preview menu with Inline selected](images/outlook-inline-preview.png)

4. Select **View → Layout → Reading pane → Fill screen** so opening a message uses the available reading area. If the ribbon menu is collapsed or arranged differently, check **Settings → Mail → Layout → Reading pane**. Available options can vary by Outlook account and layout. [Microsoft’s guide to mailbox layout](https://support.microsoft.com/en-us/outlook/change-the-look-of-your-mailbox-in-outlook-com-and-outlook-on-the-web)

   ![Outlook Reading pane menu with Fill screen selected](images/outlook-fill-screen.png)

## Optional Gmail-like behavior

- **Gmail keyboard shortcuts.** Select **Settings → General → Accessibility → Keyboard shortcuts → Gmail**, then select **Save**. Press `Shift`+`?` in Outlook to see the available shortcuts. [Microsoft’s keyboard shortcuts guide](https://support.microsoft.com/en-us/accessibility/outlook/keyboard-shortcuts-for-outlook)
- **One inbox list.** Go to **Settings → Mail → Message List**. Under **Focused Inbox**, clear **Sort messages into Focused and Other** and select **Save** if prompted. [Microsoft’s Focused Inbox guide](https://support.microsoft.com/en-us/outlook/mail/focused-inbox-for-outlook)
- **Conversation grouping.** Under **Settings → Mail → Message List → Message organization**, group messages by conversation to keep replies together as threads. You can also use **View → Messages → Conversations**. [Microsoft’s guide to conversation view](https://support.microsoft.com/en-us/outlook/training/organize-email-with-outlook-on-the-web)
- **Hide attachment previews.** In **Settings → Mail → Message List**, turn off **Show attachment previews** for a more compact message list.
- **Hide date headers.** In **Settings → Mail → Message List**, turn off **Show date headers** to remove headings such as **Today** and **Yesterday**.

## Install the unread-folder userscript

Follow the [Safari Userscripts setup](../README.md#set-up-safari-on-macos) and keep `outlook-gmail.user.js` directly in `scripts/`. Open Outlook on the web, confirm **Outlook Web Gmail tweaks** is enabled in the Userscripts popup, and reload the page.

The script bolds unread folders and collapsed parents with unread descendants. It can highlight a collapsed parent on first load when Outlook’s local folder cache contains a matching record. If the cache is unavailable or a folder can’t be matched, expand that branch once so the script can learn its current unread state. The script currently recognizes English Outlook folder labels.
