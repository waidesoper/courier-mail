# Courier

A Chrome extension for Microsoft 365 — mail, calendar, tasks and contacts in a three-pane layout — with
support for **delegated/shared mailboxes** and **sending as other users**.

Built with React and TypeScript and packaged as a Manifest V3 extension. It talks to **Microsoft
Graph** directly from the extension's service worker, so mail never passes through a third-party
server.

## Features

- **Mail**: folder tree with unread counts, message list, reading pane, search, reply /
  reply all / forward, delete, flag, mark unread, attachment download, and drag-and-drop of a
  message onto any folder in the same mailbox.
- **Favourites**: star any folder — in your own mailbox or a delegated one — to pin it above the
  tree and jump straight to it.
- **Junk and phishing**: report from the reading pane; the message is moved to Junk Email and the
  folder counts update.
- **Mail templates**: save named subject/body snippets in Settings and drop them into a new message,
  reply or forward from the template button in the composer; the body goes in at the cursor and the
  subject only fills in when the subject field is still empty. Templates support placeholders —
  `{first name}`, `{recipient}`, `{sender}`, `{me}`, `{subject}`, `{date}`, `{time}` — resolved from the
  message being written when the template is inserted; unrecognised placeholders are left as typed.
- **Categories**: every open message lists its Outlook categories as chips; add or remove them from the
  tag button, picking from the mailbox's category list or typing a new name. Category colours are not
  rendered.
- **Reactions**: messages other Outlook users reacted to show their emoji as chips under the sender
  details — the tooltip names who used it, and your own reaction is highlighted. Outlook keeps
  reactions in Exchange properties outside the Graph API, so Courier can read them but not add one.
- **Emoji reply**: the React button sends one of Outlook's six reaction emoji as a reply, to the
  sender and the other people on the message — the same fallback Outlook uses when a recipient is
  outside Exchange Online. The thread, subject prefix and quoted message come from Exchange's own
  reply draft.
- **Quick actions**: define reusable jobs in Settings — forward to fixed recipients, file the message
  into a folder across your own and delegated mailboxes, and/or call an http(s) endpoint — then run
  them from the lightning button in the reading pane, or on their own key — set one single key per
  action in Settings. Endpoint URLs and POST bodies are templates over
  the message (`{{subject}}`, `{{from}}`, `{{to}}`, `{{received}}`, `{{body}}` and friends), URL-encoded
  in the URL and sent as typed in the body, with `|raw` and `|json` available when a value needs
  different escaping.
- **Compose**: rich text, To/Cc/Bcc, attachments, a **From identity picker**, and separate HTML
  signatures for new messages, replies and forwards (each mode can also be left blank).
- **Delegated mailboxes**: add shared mailboxes (or mailboxes you have Full Access to) and
  read/send from them. Folders, calendar and contacts all follow the selected mailbox.
- **Send as / send on behalf**: add extra addresses to send from without opening that
  mailbox (distribution lists, resources, another user's address).
- **Calendar**: month or week grid with an agenda for the selected day and event creation with
  attendees. Every calendar in the mailbox — and in its delegated mailboxes — can be shown or
  hidden from the toolbar above the grid, and each calendar's events are colour-coded.
- **Contacts**: searchable contact list with a detail card, a shortcut to compose, and create,
  edit and delete of contacts in the mailbox you are viewing.
- **Tasks**: your Microsoft To Do lists with their open and completed tasks — add, edit, complete
  and delete, with a due date, importance and notes. To Do is personal to the signed-in account, so
  tasks do not follow the mailbox selector.
- **Multiple accounts** signed in at once, with an account switcher.
- **New mail alerts**: a small dot is drawn onto the toolbar icon when mail has arrived since you last
  had the app open, and a short chime plays for each new message, checked once a minute from the
  background worker — for your own mailbox and for delegated ones. The last opened folder and message
  are remembered per account, so the app reopens where you left it.
- Light and dark appearance: follows the OS until you use the toggle in the top bar, which keeps your
  choice.
- Opens as a full browser tab from the toolbar button.

## Requirements

- Chrome 116 or newer (or another Chromium browser with MV3 `identity` support)
- Node.js 20+ (only for building)
- A Microsoft 365 / Exchange Online mailbox
- Ability to register an application in Microsoft Entra ID (or get a client ID from an admin)

## 1. Build and load the extension

```bash
npm install
npm run build
```

Then open `chrome://extensions`, turn on **Developer mode**, choose **Load unpacked** and select
the `dist` folder. The toolbar button opens Courier in a tab.

The extension ID of an unpacked build is derived from the folder it was loaded from, so it stays
the same for that install location. Settings shows the exact redirect URI for the loaded build.

## 2. Register the Entra application

1. Open the [Microsoft Entra admin center](https://entra.microsoft.com) → **App registrations**
   → **New registration**.
2. Name it (for example `Courier`), choose **Accounts in this organizational directory only**,
   and create it.
3. **Authentication** → **Add a platform** → **Single-page application** and add the redirect URI
   exactly as Settings shows it:

   ```
   https://<extension-id>.chromiumapp.org/
   ```

   It must be registered as a **Single-page application** (not "Mobile and desktop"): that is what
   lets the extension redeem the authorization code with PKCE, without a client secret.
4. **API permissions** → **Add a permission** → **Microsoft Graph** → **Delegated permissions**
   and add:

   | Permission | Why |
   | --- | --- |
   | `User.Read` | Read the signed-in profile |
   | `Mail.ReadWrite` | Read and manage your mail |
   | `Mail.Send` | Send mail |
   | `Calendars.ReadWrite` | Read and create calendar events |
   | `Contacts.ReadWrite` | Read contacts |
   | `Tasks.ReadWrite` | Read and manage Microsoft To Do tasks |
   | `Mail.ReadWrite.Shared` | Read/write delegated mailboxes |
   | `Mail.Send.Shared` | Send from delegated mailboxes and send as others |
   | `Calendars.ReadWrite.Shared` | Delegated calendars |
   | `Contacts.ReadWrite.Shared` | Delegated contacts |
   | `MailboxSettings.ReadWrite` | Read the master category list for category suggestions |

   Microsoft Graph has no `MailboxSettings.ReadWrite.Shared` permission, so category suggestions
   cover your own mailbox only; delegated mailboxes fall back to the categories already on the
   message. If you were already signed in before Tasks was added, sign out and sign in again so the
   new `Tasks.ReadWrite` permission is consented to; the Tasks tab cannot read your lists without it.

5. If your tenant does not allow user consent, click **Grant admin consent**. If you are not a
   tenant administrator, Settings shows a tenant-wide admin consent link
   (`…/v2.0/adminconsent?client_id=…`) to send them. `AADSTS65001` — "consent is required" — means
   that grant is still missing for the permissions above.
6. Copy the **Application (client) ID** from the overview page.

## 3. Sign in

Paste the client ID (tenant defaults to `organizations`) in Settings, then **Sign in with
Microsoft**. Signing in saves the application settings for you, so onboarding is a single step.
Microsoft's sign-in page opens in a window, and Chrome returns to the extension when it finishes.

## 4. Delegated mailboxes and send-as

**Delegated mailboxes** (Settings → Delegated mailboxes): add the mailbox's SMTP address.
Courier verifies access by reading its Inbox. Microsoft Graph has no API to enumerate the
mailboxes you can reach, so each address has to be added once. You need Exchange **Full
Access** (or folder-level delegation) to that mailbox, and if you only have folder-level
delegation you can read the shared folders but not the whole mailbox.

**Send as** (Settings → Send as): add addresses you can send from. Exchange determines the
result:

- **Send As** permission → recipients see the address only. (An administrator must grant this;
  mailbox owners cannot grant it themselves.)
- **Send on Behalf** permission → recipients see "on behalf of".
- Neither → Graph returns `ErrorSendAsDenied`, shown verbatim in the composer.

Sent Items behaviour: messages composed inside a delegated mailbox are sent through that
mailbox and saved to **its** Sent Items. Messages sent from an extra send-as identity go
through your own mailbox and are saved to **your** Sent Items. If Exchange denies sending
through a shared mailbox (no Full Access), Courier retries with the `from` header so Send As
still works.

## Develop

```bash
npm run watch      # rebuild dist on change
npm run typecheck
```

After a rebuild, press the reload button for the extension on `chrome://extensions`. Courier is
an extension page, not a web app: the UI needs `chrome.*` APIs, so opening the Vite dev server in
a normal tab will not work.

## Release

```bash
npm run release patch     # 0.1.0 -> 0.1.1
npm run release minor     # 0.1.0 -> 0.2.0
npm run release major     # 0.1.0 -> 1.0.0
npm run release 1.4.2     # exact version
```

One command does the whole release. It bumps the version in `package.json`, `package-lock.json`
and `public/manifest.json`, builds, writes `release/courier-<version>.zip` with `manifest.json` at
the top of the archive, commits the bump, tags it, pushes and creates the GitHub release with the
zip attached.

It needs a clean working tree, the `gh` command, and `gh auth login` done once. `--dry-run` does the
bump, build and zip, then puts the version files back and deletes the zip, so nothing is committed
or published:

```bash
npm run release minor -- --dry-run
```

Use `gh release delete <tag> --cleanup-tag` to remove a release that came out wrong; the commit and
the tag then need to be undone by hand.

## Architecture

```
public/manifest.json  Manifest V3 (identity, storage, tabs; Graph + Entra host permissions)
src/background/       Extension service worker
  index.ts            Registers the message router, opens the app tab
  auth.ts             Authorization code + PKCE via chrome.identity, token refresh
  graph.ts            Microsoft Graph REST client (mail, contacts, calendar, send-as)
  handlers.ts         Message handlers (mailbox and identity checks)
  config.ts           chrome.storage.local: registration, accounts, tokens
src/renderer/         React app page
src/shared/           Message types shared by both sides
```

Security notes:

- Tokens are stored in `chrome.storage.local` in the browser profile. Unlike a desktop app there
  is no OS keychain available, so anyone who can read the profile directory can read them; sign
  out to delete them.
- The app page runs under the extension CSP (`script-src 'self'`) and talks to the service worker
  only through `chrome.runtime` messages.
- Message HTML is sanitized with DOMPurify and rendered in a sandboxed iframe with a strict
  CSP. Remote images are blocked until you choose to load them, unless the sender is on the trusted
  senders list (Settings → Trusted senders: an address or a whole `@domain`), in which case they load
  straight away. "Always trust this sender" in the image banner adds one in place.
- The Graph host permission is limited to `graph.microsoft.com` and `login.microsoftonline.com`;
  the extension never injects scripts into other pages.
- Every request validates that the mailbox and From address belong to the signed-in account.

## Known limitations

- Chrome terminates idle service workers, so the folder cache is dropped when the worker sleeps;
  folders are re-read on the next request.
- Graph delegated access does not support change notifications for shared mailboxes; Courier
  polls the open folder every 90 seconds.
- Inline (`cid:`) images in received mail are resolved from their attachments and displayed with
  the message, within 4 MB per image and 10 MB per message; past that they stay broken. Remote
  images work after "Show images", or immediately for trusted senders.
- Attachments up to 3 MB go inline with the send request. Larger files are built into a draft and
  uploaded in 320 KiB chunks through a Graph upload session before the draft is sent; one message
  can carry up to 150 MB (Graph's session ceiling), though the tenant's own message-size limit
  usually applies first and is reported by Exchange when it does.
- No offline cache: the message list is read from Graph each time.
- Exchange on-premises is not supported — Graph requires Exchange Online (or a hybrid mailbox
  in Exchange Online).
- Archive mailboxes are not accessible through the mail API (a Graph limitation).
- **Report junk** and **Report phishing** move the message to Junk Email but nothing is submitted
  to Microsoft: Graph has no reporting endpoint for delegated mail and Exchange Web Services is
  retired. Use the Outlook Report Message add-in where Microsoft also needs to receive the report.
- Messages can only be dragged between folders of the same mailbox; moving to another mailbox
  would need a copy and delete, which Courier does not do yet.
- A quick action's folder move only runs when the open message is in that folder's mailbox. Courier
  refuses the action before doing anything rather than forwarding and silently skipping the move.
- New mail is detected by polling the active account's own Inbox once a minute while the browser is
  running (Graph push subscriptions need a public webhook this extension does not have). The Inbox of
  your own mailbox **and of every delegated mailbox** is checked; each is tracked separately, so the
  dot covers only mail that arrived since that mailbox was last on screen. Opening the app, coming back
  to its tab, or loading a mailbox's list counts as looking at it. A delegated mailbox that Graph
  refuses to read (no Full Access, consent missing) is skipped quietly instead of stopping the others.
  Nothing is delivered while the browser is closed.
- The chime needs the extension's offscreen audio page, which Chrome allows for audio playback; if a
  profile blocks it the badge still updates and the chime is skipped silently.
