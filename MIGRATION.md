# Migrating from 1.x to 2.0

2.0 changes some defaults and tool behaviour. Most setups need one setting checked, or nothing. This guide is in two parts:

- [For people running the server](#for-people-running-the-server): your client config.
- [For agents and prompt authors](#for-agents-and-prompt-authors): tool calls that now behave differently.

## For people running the server

### The 30-second check

Run this. It reads your MCP client configs (Claude Desktop, Claude Code, Cursor, Windsurf, VS Code project files), finds the proton-mail-mcp entries, and says what 2.0 changes for each. It prints setting names only, never passwords, and changes nothing:

```sh
npx -y proton-mail-mcp@2 migrate
```

From a source checkout: `node build/index.js migrate`. For a config file somewhere else: `migrate --config /path/to/config.json`.

Then answer the questions below.

### 1. Did you set `PROTONMAIL_HOST`?

| Your config | What happens in 2.0 | What to do |
|---|---|---|
| `PROTONMAIL_HOST` is set (e.g. `127.0.0.1` for Bridge, or `smtp.protonmail.ch`) | Nothing changes. With `PROTONMAIL_PORT` unset, the port is still 587 for a remote host such as `smtp.protonmail.ch`, as in 1.x; for a host on this machine (`127.0.0.1`, `localhost`) it is now Bridge's 1025. | Nothing, unless `PROTONMAIL_HOST` is this machine and `PROTONMAIL_PORT` is unset: then set the SMTP port Bridge shows. |
| `PROTONMAIL_HOST` is **not** set | 1.x sent mail through `smtp.protonmail.ch:587` with an SMTP token. 2.0 sends through Proton Mail Bridge at `127.0.0.1:1025`, using the Bridge password. | Keep the 1.x behaviour: run `migrate --write`, which adds `PROTONMAIL_HOST=smtp.protonmail.ch` and `PROTONMAIL_PORT=587`. Or switch to Bridge: set `PROTONMAIL_HOST=127.0.0.1` and the SMTP port, security and password shown in Bridge. Bridge moves to another port when 1025 is taken, and "SSL" there means `PROTONMAIL_SECURE=true`. `proton-mail-mcp doctor` finds the right port and setting for you. |

`migrate --write` backs each file up first, to `<file>.pre-2.0.0-backup`. Close the client before running it, and restart it afterwards.

While `PROTONMAIL_HOST` is unset, the server says so at startup and in `check_connection`.

### 2. Do you have `NODE_TLS_REJECT_UNAUTHORIZED=0`?

1.x needed it for IMAP: Bridge's certificate was checked against the wrong name and always rejected. 2.0 checks it properly, and it trusts the system certificate store for Bridge on `127.0.0.1`, where Bridge installs its certificate on macOS. The variable turns off certificate checks for every connection the server makes, so remove it:

1. Delete `NODE_TLS_REJECT_UNAUTHORIZED` from the server's `env`.
2. Restart the client and run `check_connection`. Expect `login accepted` for IMAP and SMTP.
3. If the certificate is rejected (common on Linux), export it from Bridge (Settings → Advanced → Export TLS certificates) and set `NODE_EXTRA_CA_CERTS` to the exported certificate file in the server's `env`. Use `127.0.0.1` as the host, not `localhost`.

**Bridge on another machine or in a container?** Bridge's certificate is only valid for `127.0.0.1`, so it can't be verified at any other address, and removing the variable will break the connection. Either reach Bridge through a tunnel to `127.0.0.1` (for example `ssh -L 1143:127.0.0.1:1143 -L 1025:127.0.0.1:1025 bridge-host`) and then remove it, or keep it knowing that it turns off certificate checks. `migrate`, the startup warning and `check_connection` tell the two cases apart.

`migrate` points out this variable but doesn't remove it, because whether you can remove it depends on step 3 and on where Bridge runs.

### 3. Is anything else listening on Bridge's ports?

Without SSL, 2.0 sends credentials only after upgrading the connection with STARTTLS. A program that doesn't offer STARTTLS on that port, such as a local mail catcher (Mailpit and MailHog both default to 1025), now gets refused instead of receiving your password. If `check_connection` reports something other than Bridge on a port, it suggests the port Bridge is actually on.

### 4. Moving from an npx config to the bundle?

If you install the `.mcpb` bundle in Claude Desktop, remove the old `npx` entry from `claude_desktop_config.json`, so the server doesn't run twice. `migrate` reads client config files, not bundle settings: check the bundle's settings form yourself.

### 5. Not ready to move?

Pin 1.x in the client config: replace `"proton-mail-mcp"` with `"proton-mail-mcp@1"` in `args`. `npx -y proton-mail-mcp` with no version moves to 2.0 on its own.

### New in 2.0 that you might want

- **One-click install**: an MCP Bundle (`.mcpb`) for Claude Desktop, with a settings form. See the README.
- **`check_connection`** and **`proton-mail-mcp doctor`**: say which port, TLS setting or password is wrong.
- **`PROTONMAIL_PASSWORD_COMMAND` / `PROTONMAIL_PASSWORD_FILE`**: keep the Bridge password in the Keychain or a file instead of every client config.
- **`ALLOW_FILE_ATTACH_DIR`**: let send_email and save_draft attach files from a folder you choose.

## For agents and prompt authors

Every tool still exists under the same name, and existing arguments keep their names. What changed is behaviour: some calls are now refused with an error that says what to do instead, some results are worded differently, and there are new arguments.

### Calls that now fail, or do something different

| 1.x call | 2.0 behaviour | Do this instead |
|---|---|---|
| `delete_message` / `delete_thread` with `permanent: true` | Refused without confirmation. With it, the message is moved to Trash and removed there, which is the only way Proton deletes for good (1.x only removed the folder's label and left the message in All Mail). | Add `confirm: true` (after checking with the user). `bulk_delete` already required it. |
| A move or delete given an All Mail or Starred UID | Acted on the same message in its real folder (and says so), or refused with a reason. Bridge refuses moves out of those views. | Nothing to do. |
| A send, reply, reply-all or forward to more than 50 unique addresses (To, Cc and Bcc together) | Refused, in the dry run too. | Split it into smaller sends. For a reply-all on a large thread, use `reply_email` with a shorter `cc` list. |
| `since` later than `before` | Refused ("swap them"). | Swap them. |
| `reply_all_email` with extra `cc` | The extra Cc always stays in Cc; To is chosen only from the original's participants (an extra Cc used to become To on a self-addressed original). | Nothing to do. |
| `bulk_move` / `bulk_delete` from All Mail or Starred | Each message is acted on from its real folder, or filed straight into the destination if it's in no folder; at most 100 per call, and the dry run predicts the same. | Narrow large selections. |
| The same flag in `flagsToAdd` and `flagsToRemove` | Refused. | Put it in one list. |
| `list_messages` paging with `beforeUid` = smallest UID on the page | That skipped messages: Bridge's UID order isn't date order. `beforeUid` is now only a "UID below N" filter, or the paging key with `sortByUid: true`. | Pass the `cursor` value the previous page ended with. `search_messages` pages the same way. |
| `move_message` / `bulk_move` / `move_thread` into `Labels/…` | Refused (Bridge only added the label, and the tool reported a move). | `update_message_labels` / `bulk_update_labels`. |
| `move_message` / `bulk_move` into the folder the message is already in | Refused (Bridge gave it a new UID). | Nothing to do. |
| Flags `\Recent` or `\Deleted` | Refused. `\Recent` is server-managed; `\Deleted` doesn't delete on Proton. | `\Seen` for read state; `delete_message` to delete. |
| A flag without its backslash (`Seen`) or in another case (`\seen`) | Refused with "Did you mean `\Seen`?" (it was stored as a keyword Bridge drops). | Use the exact system flag. |
| `create_folder("Receipts")` | Creates `Folders/Receipts` (it used to fail). | Nothing, or pass the full path. |
| `save_draft` with `replaceDraftUid` of an unrelated draft | Refused when the subject differs and no recipient is shared. | Check the UID, or add `replaceUnrelated: true`. |
| `search_messages` with `hasAttachment: true` | Counts attached files only; images embedded in the body no longer count. No longer skips messages under 5 KB. `hasAttachment: false` now works. | Use `attachmentName` / `attachmentType` to find embedded images; they match those too. |
| `forward_email` with attachments | Forwards attached files but not images embedded in the original body. | List them with `attachmentParts` to include them. |
| `search_messages` with `subject` | Matches the decoded subject, so emoji, accents and multi-word phrases now match. | Nothing to do. |
| A bulk tool with `match: {}` | Refused: an empty match selects the whole folder. | Give at least one criterion. |
| `send_email` etc. with `Name <addr>`, `"Doe, Jane" <addr>` or `;`-separated lists | Accepted (it used to be refused). | Nothing to do. |
| `send_email`, `reply_email`, `reply_all_email`, `forward_email`: reading the result | 1.x waited about 30 s and returned `[sent-copy:verified]` or `[sent-copy:unverified]`. 2.0 waits about 5 s, can return `pending`, and adds a second word in the brackets, e.g. `[sent-copy:pending smtp:accepted]`. | Parse `sent-copy:(verified\|pending\|unverified)` as the first word inside the brackets. None of them means the send failed. Pass `verifySent: "wait"` for 1.x timing. |
| `reply_email` on a message you sent | Goes to the people you sent it to, as mail apps do (1.x replied to you). It can now reach other people. | Check with `dryRun: true` first. |
| `download_attachment` with `saveTo` and a file already there | Refused unless `overwrite: true`. Hidden names (a file or folder starting with `.`) are refused too. | Pass `overwrite: true`, or pick another name. |
| Anything that matched the literal `[END UNTRUSTED EMAIL BODY]` | The markers carry a random token per call: `[BEGIN UNTRUSTED EMAIL BODY <token>]` … `[END UNTRUSTED EMAIL BODY <token>]`. The same goes for `UNTRUSTED ATTACHMENT TEXT`. | Match `\[END UNTRUSTED EMAIL BODY [0-9a-f]{8}\]` and take the END whose token matches BEGIN's. |
| Anything that parsed the subject in message rows | The subject is quoted as a JSON string (`\| "Re: Q3 plan"`), and the subject, sender and snippet stay on one line. | Parse the subject as a JSON string. |
| `since` / `before` (search, count, bulk `match`, `top_senders`) and `mark_all_read` `olderThan` | UTC calendar days, the zone every timestamp is shown in. In 1.x Bridge read `since` in its local time and `before` in UTC. | Give UTC dates. |
| `move_thread` / `delete_thread` / `flag_thread` with `acrossFolders: false` (the default) | Acts only in the seed message's own folder. A seed in a custom folder used to reach the whole thread through All Mail. | Pass `acrossFolders: true` to act on the whole thread. |
| The same address in To, Cc and Bcc (any case) | Sent once: To wins over Cc, Cc over Bcc. The result says how many duplicates were dropped. | Nothing to do. |
| Anything that matched the text `Command failed` | IMAP refusals now carry the server's reason ("the mail server refused the request: …"). | Match on the reason, or on `isError`. |
| Anything that parsed `[Dry-run]` bulk output for `UIDs (up to 50):` | Bulk dry runs list one message per line: `UID n \| date \| From/To \| subject`. | Parse the rows. |
| Anything that parsed `N messages in FOLDER:` or `N messages found:` | Now `Showing N of M messages in FOLDER:` when there are more pages, and `1 message` in the singular. Mail the account sent shows `To:` instead of `From:`, except mail it sent only to itself, which keeps `From:`. `\Recent` isn't listed. | Parse the rows, not the header line. |

### Names are more forgiving

Folder arguments resolve `sent`, `spam`, `archive`, `all mail`, other case (`folders/work`) and bare names (`Work` → `Folders/Work`). A miss suggests the closest names. Label arguments take `Work` or `Labels/Work` in any case. Exact names work as before and cost nothing extra.

### New arguments and tools

| Tool | New | What it does |
|---|---|---|
| `check_connection` | new tool | Diagnose the IMAP/SMTP connection and say which setting to change. |
| `send_draft` | new tool | Send a draft from Drafts to its To/Cc/Bcc, then remove it. For a reply, pass `threadWith: {folder, uid}` of the original: Bridge drops a saved draft's threading headers, and this restores them. Refuses a draft without a subject, as `send_email` does, and more than 50 unique recipients. |
| `reply_email`, `reply_all_email`, `forward_email` | `saveAsDraft` | Save to Drafts for review instead of sending. |
| `send_email`, `save_draft` | attachment `path` | Attach a file from `ALLOW_FILE_ATTACH_DIR` instead of passing base64. |
| `save_draft` | `attachments` | Attach files to a draft (base64 `content` or `path`), as `send_email` does. |
| `list_messages`, `search_messages` | `cursor` | Page in date order. Results also report the total. A cursor works only with the folder and search it came from. |
| `read_message` | `showLabels` | List the labels the message carries. Unread mail says how to mark it read. |
| `delete_folder` | `dryRun`, `moveContentsTo` | Preview the nested folders and counts; move the mail elsewhere before deleting. |
| `download_attachment` | `asText` | Return a text, JSON, XML or CSV attachment as text instead of base64. |
| `download_attachment` | `overwrite` | With `saveTo`: replace a file that already exists. |
| `send_email`, `reply_email`, `reply_all_email`, `forward_email`, `send_draft` | `verifySent` | `"quick"` (default): look for the Sent copy for about 5 s, then report `pending`. `"wait"`: about 30 s, as in 1.x. |
| `move_message`, `delete_message` | `dryRun` | Preview the move or delete, with the message's date, sender and subject. A permanent delete's dry run needs no `confirm`. |
| `delete_message`, `delete_thread` | `confirm` | Required with `permanent: true`. |
| `save_draft` | `replaceUnrelated` | Replace a draft that looks unrelated. |

### Results now say more

- When a message is shown in more than one mailbox (same Bridge internal ID), moving or deleting it says where else it changes. Thread results list every affected copy and flag partial failures with `[partial]`.
- Thread previews list each message's folder, UID, date and subject. Dry runs of send tools list Bcc addresses and say SMTP wasn't checked.
- The server sends instructions when it connects. They cover per-folder UIDs, labels vs folders, Bridge's up-to-a-minute propagation delay, dry runs and drafts.
