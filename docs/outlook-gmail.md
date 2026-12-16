# Outlook Web Gmail tweaks

Set up Outlook on the web for a Gmail-like workflow inspired by Gmail’s **Terminal** theme. The userscript works in **light and dark mode**.

**Controlled by Outlook settings**

- Choose Light or Dark. In dark mode, turn on **Light Reading Pane** to give opened messages a light background.
- Put message previews inline with the subject and use **Fill screen** when opening a message.
- Turn off **Focused Inbox** to use a single inbox, and group related replies into conversations.
- Hide attachment previews and date headers for a more compact message list.
- Switch to Gmail keyboard shortcuts.

**Added by the userscript**

- Soften message dividers and distinguish read and unread messages in both themes.
- Hide column headers by default and restore them from **Sort → Show → Column Headers**.
- Bold unread folders and collapsed parents with unread descendants.
- Choose **Show**, **Show if Unread**, or **Hide** for folders, and use **More** to reveal hidden folders.

### Dark mode

![Outlook in dark mode with the Home ribbon, app rail, full inbox, nested folders, a bold collapsed Projects folder with no unread count, and More](images/outlook-inbox-dark.png)

### Light mode

![The same Outlook inbox and folders in light mode, with a white message list](images/outlook-inbox-light.png)

*Both inbox screenshots show the same Outlook folder layout. **Projects** is bold and collapsed because a subfolder has unread mail. **Events** is expanded to show the nesting, and **More** is visible below the main list. Mailbox labels and message text use fictional replacements. The close-up feature demonstrations use a local mock mailbox.*

## Configure Outlook

### Appearance

Open **Settings → General → Appearance**. Under **Dark mode**, choose **Light** for a white message list or **Dark** for the Terminal-inspired appearance. Choose **Save** if prompted. [Microsoft’s guide to Outlook dark mode](https://support.microsoft.com/en-us/outlook/dark-mode-in-outlook-com-and-outlook-on-the-web)

#### Dark mode with a light reading pane

In dark mode, open **View → Light Reading Pane**. The Outlook interface and message list stay dark while opened messages use a light background. Once enabled, the ribbon button reads **Dark Reading Pane**, the action that switches the pane back. If you don’t see the ribbon control, look for **Turn on the lights** in the open message’s toolbar or its **More** menu. [Microsoft’s guide to reading messages in dark mode](https://support.microsoft.com/en-us/outlook/dark-mode-in-outlook-com-and-outlook-on-the-web#why-does-my-reading-pane-have-a-dark-background)

![Outlook View ribbon showing Dark Reading Pane as the action to switch back](images/outlook-view-ribbon.png)

### View ribbon

- **Messages → Message preview → Inline** puts the preview on the same line as the subject, like Gmail.

  ![Outlook Message preview menu with Inline selected](images/outlook-inline-preview.png)

- **Layout → Reading pane → Fill screen** uses the available reading area when you open a message. If the ribbon is arranged differently, check **Settings → Mail → Layout → Reading pane**. Available layouts can vary by account. [Microsoft’s mailbox layout guide](https://support.microsoft.com/en-us/outlook/change-the-look-of-your-mailbox-in-outlook-com-and-outlook-on-the-web)

  ![Outlook Reading pane menu with Fill screen selected](images/outlook-fill-screen.png)

### Message List

Open **Settings → Mail → Message List**. Each of these settings is optional.

| Setting | Gmail-like choice | What it does |
| --- | --- | --- |
| **Focused Inbox** | Clear **Sort messages into Focused and Other** | Shows one inbox list. |
| **Message organization** | Group messages by conversation | Keeps related replies together as a thread. **View → Messages → Conversations** also controls grouping. |
| **Show attachment previews** | Turn off | Removes attachment previews from the message list for a more compact view. |
| **Show date headers** | Turn off | Removes group labels such as **Today** and **Yesterday**. |

[Microsoft’s Focused Inbox guide](https://support.microsoft.com/en-us/outlook/mail/focused-inbox-for-outlook) · [Microsoft’s mailbox layout and conversation guide](https://support.microsoft.com/en-us/outlook/change-the-look-of-your-mailbox-in-outlook-com-and-outlook-on-the-web#enable-or-disable-conversation-view)

### Gmail keyboard shortcuts

Open **Settings → General → Accessibility**, choose **Gmail** under **Keyboard shortcuts**, and save. Press `?` (usually `Shift`+`/`) in Outlook to see the available shortcuts. [Microsoft’s Outlook keyboard shortcut reference](https://support.microsoft.com/en-us/accessibility/outlook/keyboard-shortcuts-for-outlook)

## Install the userscript

Follow the [Safari Userscripts setup](../README.md#set-up-safari-on-macos) and keep [outlook-gmail.user.js](../userscripts/outlook-gmail.user.js) directly in `userscripts/`. Open Outlook on the web, enable **Outlook Web Gmail tweaks** in the Safari Userscripts popup, and reload the page. Folder detection and column header controls currently use English Outlook labels.

## What the userscript does

### Message list styling

The list uses white in light mode and a near-black background in dark mode. Both modes soften row dividers and give unread messages a subtle background tint. Unread senders and subjects use Outlook’s theme accent. Read senders and subjects are semibold and use the gray sampled from Outlook’s unread previews when available. Read previews are more muted. Outlook’s Appearance setting controls which palette the script uses.

### Column headers

The **From**, **Subject**, and **Received** headers start hidden. Open the sort menu above the inbox, usually labeled **By Date**, and check **Show → Column Headers** to bring them back. Clear the checkbox to hide them again. The sort and filter controls remain available above the list, and your checkbox choice persists in this browser.

![Illustrated sort menu showing the checked Column Headers option under Show and the restored column headers](images/outlook-demo-columns.png)

### Unread folders and collapsed parents

A folder with unread mail is bold. A collapsed parent is also bold when any descendant contains unread mail. The script uses Outlook’s local folder cache to detect collapsed descendants when it can match them. If a collapsed branch is missing from the cache or can’t be matched, expand it once so the script can learn the unread state of the folders Outlook renders.

### Folder visibility

Right-click a folder and open **Visibility** below **Change folder count**. The script saves these choices in your browser.

| Choice | Behavior |
| --- | --- |
| **Show** | Keeps the folder visible. |
| **Show if Unread** | Shows the folder when it or any descendant has unread mail. It appears in its normal position in the main list. |
| **Hide** | Moves the folder out of the main list. A descendant that qualifies to be shown can bring its hidden parent back into the main list. |
| **Use parent setting** | Removes a subfolder’s own choice so it inherits its parent’s setting again. |

A visible parent shows all its children when expanded. Select **More** below the folders to open a separate section for hidden folders. You can open folders or change their visibility from there. Select **Less** to close that section.

![Illustrated example of setting Visibility to Hide and finding the folder under More](images/outlook-demo-visibility.gif)
