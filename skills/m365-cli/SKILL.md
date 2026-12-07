---
name: "M365 CLI"
description: "Microsoft 365 CLI for Teams, Mail, Calendar, OneDrive/SharePoint, and org/person lookup operations via terminal"
alwaysAllow: ["Bash"]
---

# m365-cli — Microsoft 365 CLI

A command-line tool that gives AI agents direct access to Microsoft 365 services (Teams, Mail, Calendar, OneDrive/SharePoint, org/person lookup) via the terminal.

**Minimum CLI version for this skill:** `m365 0.1.16`. If `m365 --version` reports an older version, update the CLI before using the commands documented below.

## Setup for AI Agents

This section describes how you (the AI agent) should install and configure the CLI in your environment. **Always start with Step 0 to check if the CLI is already installed** — skip installation if it is.

### Step 0: Check if already installed

Before installing, check whether the CLI is already present and functional:

```bash
m365 --version 2>/dev/null
```

- **If the command succeeds** and reports version `0.1.16` or newer → **skip to Step 4 (Login check)**.
- **If the command succeeds** but reports an older version → proceed to Step 1 to update.
- **If the command fails** (not found) → proceed to Step 1 to install.

### Step 1: Run the installer (skip if already installed)

Launch the one-liner install script. This downloads and installs the `m365` binary to the user's home directory.

**macOS / Linux:**
```bash
curl -fsSL https://arenas.blob.core.windows.net/releases/m365-cli/install.sh | bash
```

**Windows (PowerShell):**
```powershell
irm https://arenas.blob.core.windows.net/releases/m365-cli/install.ps1 | iex
```

**User interaction required:** The OS may prompt the user for permission before the script can execute:
- **macOS** — Gatekeeper may block the downloaded binary. The user needs to allow it in System Settings → Privacy & Security, or approve the system dialog.
- **Windows** — The PowerShell script requests Administrator elevation (needed to add a Windows Defender exclusion). The user must approve the UAC prompt.
- **Linux** — No special permission needed.

After launching the installer, tell the user what you did and ask them to approve any OS-level prompts that appear.

### Step 2: Wait for user confirmation

Ask the user to confirm that the installation completed successfully. Do not proceed until the user confirms — the installer may fail silently or the user may need to take action on OS prompts.

### Step 3: Verify installation

After user confirmation, verify the binary is in place:

**macOS / Linux:**
```bash
test -f ~/.local/bin/m365 && echo "installed" || echo "not found"
```

**Windows (PowerShell):**
```powershell
Test-Path "$env:LOCALAPPDATA\m365-cli\m365.exe"
```

**If the binary is not found yet:** On Windows, Defender may scan the newly downloaded binary before it becomes available. Wait 5–10 seconds and check again — retry up to 3 times before reporting failure to the user.

Also verify the binary is on PATH and functional:
```bash
m365 --help
```

If `m365` is not found on PATH, the user may need to restart their terminal (or the agent session) for PATH changes to take effect.

### Step 4: Login check

First check if already logged in:

```bash
m365 status --json 2>/dev/null
```

- **If the state is `"valid"`** → already authenticated, **skip to Step 5**.
- **If not logged in or expired** → run login below.

Authenticate with Microsoft 365 using the **absolute path** to the binary (since PATH may not include the install directory in the current session):

**macOS / Linux:**
```bash
~/.local/bin/m365 login
```

**Windows (PowerShell):**
```powershell
& "$env:LOCALAPPDATA\m365-cli\m365.exe" login
```

This opens the user's browser for Microsoft Entra ID sign-in. The user must complete the browser-based authentication. After login, verify the session:

**macOS / Linux:**
```bash
~/.local/bin/m365 status
```

**Windows (PowerShell):**
```powershell
& "$env:LOCALAPPDATA\m365-cli\m365.exe" status
```

### Step 5: Install this skill

Copy the skill file (this `SKILL.md`) into the agent's skill directory. The exact location depends on the agent platform:

- **Claude Code** — Place in the project's `.claude/skills/m365-cli/SKILL.md`, or install via `claude plugin add`
- **Eureka / Craft Agent** — Place in the workspace's `skills/m365-cli/SKILL.md`
- **Other agents** — Consult the agent's documentation for where to place skill/instruction files

### Step 6: Ask the user to restart

After installing the CLI and the skill file, tell the user:

> Please restart the Eureka app so the new m365-cli skill gets loaded. After restart, you'll be able to use M365 CLI commands for Teams, Mail, Calendar, and OneDrive/SharePoint directly. Try saying:
> - "Say hi to Alex on Teams"
> - "Schedule a 30min 1:1 with Sarah for 3PM tomorrow"
> - "What emails did I get from my manager today?"

Most agents load skill files at startup, so the skill won't be available until the app is restarted.

After restart, `m365` should be on PATH. All commands in the rest of this document assume `m365` is available directly.

## Updating CLI and Skill

When a command starts failing after previously working — especially errors like `Tool '<Name>' not found`, `Unknown action`, missing parameters, or behavior that suggests the Microsoft 365 MCP server changed — update both the CLI binary and this skill. The CLI contains the actual MCP tool mappings; the skill contains the agent-facing command list and workflows.

### Update the CLI binary

Re-run the installer for the user's platform:

**macOS / Linux:**
```bash
curl -fsSL https://arenas.blob.core.windows.net/releases/m365-cli/install.sh | bash
```

**Windows (PowerShell):**
```powershell
irm https://arenas.blob.core.windows.net/releases/m365-cli/install.ps1 | iex
```

Then verify:
```bash
m365 --version
m365 status --json
m365 teams --help
```

If working from this source repo before a release is published, build and use the local binary for validation:
```bash
cargo run --manifest-path m365-cli/Cargo.toml -- --version
cargo run --manifest-path m365-cli/Cargo.toml -- teams <action> --help
```

### Update the skill file

After the CLI is updated, update the installed `m365-cli` skill so agents know the latest commands and compatibility notes.

- **Eureka / Craft Agent:** copy this repo's `skills/m365-cli/SKILL.md` into the workspace skill location, then restart Eureka so the skill is reloaded.
- **Claude Code:** update the project's `.claude/skills/m365-cli/SKILL.md` or reinstall the plugin, then restart the agent session.
- **Other agents:** replace their installed `m365-cli/SKILL.md` with the latest version and restart if skills are loaded at startup.

### Compatibility troubleshooting workflow

1. Run `m365 <service> <action> --help` to confirm the local CLI knows the command and parameters.
2. If the command reaches the MCP server but fails with a tool/schema error, update the CLI binary first.
3. If the CLI works but the agent uses stale command names or parameters, update/reinstall the skill file.
4. After updating, retry a minimal harmless command first, such as `m365 teams send-message-to-self content="test" --json`.

## Usage Pattern

```
m365 <service> <action> [key=value ...] [--json]
```

**Always use `--json` for programmatic access.** Parse the JSON output to extract data.

Use `m365 <service> <action> --help` for detailed parameter info on any listed action.

### Choosing `who` vs `me`

For org/person related questions, prefer `m365 who` over `m365 me`. Use `who` for employee lookup by name or alias, managers/direct reports, full reporting chains, org size/depth, span of control, profile photo URLs, and filtering people by department/cost center/title/office. Use `me` only when you need raw Microsoft Graph profile details by UPN/GUID or current-user profile fields.

## Services & Actions

### teams — Microsoft Teams (30 listed actions + 1 hidden compatibility action)
| Action | Parameters | Description |
|--------|-----------|-------------|
| `list-teams` | *(none — uses signed-in user)* | List Teams the user belongs to |
| `get-team` | **teamId** (required), select, expand | Get details of a specific team |
| `list-channels` | **teamId** (required), select, filter | List channels in a team |
| `get-channel` | **teamId**, **channelId** (required), select, filter | Get details of a specific channel |
| `create-channel` | **teamId**, **displayName** (required), description | Create a new channel |
| `create-private-channel` | **teamId**, **displayName** (required), description | Create a private channel (owner = signed-in user) |
| `update-channel` | **teamId**, **channelId** (required), displayName, description | Update channel properties |
| `list-channel-members` | **teamId**, **channelId** (required), top | List members of a channel |
| `add-channel-member` | **teamId**, **channelId**, **userId** (required) | Add a member to a channel |
| `update-channel-member` | **teamId**, **channelId**, **membershipId**, **role** (required) | Update a channel member's role |
| `list-channel-messages` | **teamId**, **channelId** (required), top | List messages in a channel (top: default 20, max 50) |
| `post-channel-message` | **teamId**, **channelId**, **content** (required), contentType, subject, mentions, importance, adaptiveCardJson | Post a message to a channel |
| `reply-to-channel-message` | **teamId**, **channelId**, **messageId**, **content** (required), contentType, mentions, importance, adaptiveCardJson | Reply to a channel message |
| `list-channel-message-replies` | **teamId**, **channelId**, **messageId** (required), maxReplies | Get replies to a specific channel message thread |
| `get-chat` | **chatId** (required) | Get details of a specific chat |
| `list-chats` | memberUpns, topic, fetchAllPages | List recent chats. Unfiltered returns only the ~50 most recent; `topic`/`memberUpns` filters scan up to 200. No paging cursor — check `hasMoreResults` and narrow with filters |
| `create-chat` | **chatType**, **members_upns** (JSON array, required), topic | Create a new chat |
| `update-chat` | **chatId** (required), topic | Update chat properties |
| `delete-chat` | **chatId** (required) | Delete a chat (irreversible) |
| `list-chat-members` | **chatId** (required) | List members of a chat |
| `add-chat-member` | **chatId** (required), userId, userodata_bind, **roles** (required) | Add a member to a chat (pass userId for convenience or userodata_bind for raw Graph URL) |
| `list-chat-messages-all` | **chatId**, **range** (required, e.g. 2h/7d/30m) | Fetch all messages in a chat within a time range (handles pagination automatically) |
| `get-chat-message` | **chatId**, **messageId** (required) | Get a specific chat message |
| `delete-chat-message` | **chatId**, **messageId** (required) | Delete a chat message (irreversible) |
| `post-message` | **chatId**, **content** (required), contentType, mentions, importance, adaptiveCardJson | Send a message to a chat (supports @mentions, HTML, Adaptive Cards) |
| `update-chat-message` | **chatId**, **messageId**, **content** (required), contentType | Update a chat message |
| `send-message-to-self` | **content** (required), contentType, mentions, importance, adaptiveCardJson | Send a message to yourself |
| `search-teams-messages` | **message** (required), conversationId | Natural language search across Teams messages |
| `search-team-messages-query-parameters` | **queryString** (KQL, required), from, size | Search Teams messages via structured KQL queries (exact keywords, sender, date ranges) |
| `get-rich-message-formats` | *(none)* | Reference guide for composing rich Teams messages (HTML, @mentions, Adaptive Cards) |

`list-chat-messages` remains functional for compatibility but is intentionally hidden from help/docs. Prefer `list-chat-messages-all`.

### mail — Outlook Mail (22 actions)
| Action | Parameters | Description |
|--------|-----------|-------------|
| `search-messages` | **message** (required), conversationId | Natural language email search (may take ~30s) |
| `search-messages-query-parameters` | **queryParameters** (required, OData string starting with `?`) | Search emails via raw OData query parameters (faster, deterministic; prefer over search-messages when expressible). `$search` and `$filter` cannot be combined |
| `get-message` | **id** (required), preferHtml, bodyPreviewOnly | Get a specific email by ID |
| `create-draft-message` | subject, body, to, cc, bcc, contentType | Create a draft email |
| `update-draft` | **messageId** (required), to, cc, bcc, subject, body, sensitivity, attachmentUris, directAttachments | Update a draft email (sensitivity: Normal, Personal, Private, Confidential) |
| `send-draft-message` | **id** (required) | Send a draft email |
| `send-email-with-attachments` | to, cc, bcc, subject, body, contentType, localFiles, directAttachments, attachmentUris | Send email with attachments (contentType: Text or HTML) |
| `delete-message` | **id** (required) | Delete an email |
| `update-message` | **id** (required), subject, body, contentType, categories, importance, sensitivity | Update email properties (sensitivity: Normal, Personal, Private, Confidential) |
| `flag-email` | **messageId**, **flagStatus** (required), mailboxAddress | Flag an email for follow-up |
| `reply-to-message` | **id** (required), comment, preferHtml, toRecipients, ccRecipients, bccRecipients, sendImmediately | Reply to sender (creates draft by default; set sendImmediately=true to send) |
| `reply-all-to-message` | **id** (required), comment, preferHtml, toRecipients, ccRecipients, bccRecipients, sendImmediately | Reply to all recipients (creates draft by default; set sendImmediately=true to send) |
| `reply-with-full-thread` | **messageId** (required), introComment, preferHtml, additionalTo, additionalCc, additionalBcc, replyAll, includeOriginalNonInlineAttachments, sendImmediately | Reply with full conversation (creates draft by default; set sendImmediately=true to send) |
| `reply-all-with-full-thread` | **messageId** (required), introComment, preferHtml, additionalTo, additionalCc, additionalBcc, includeOriginalNonInlineAttachments, sendImmediately | Reply all with full conversation (creates draft by default; set sendImmediately=true to send) |
| `forward-message` | **messageId** (required), additionalTo, introComment, preferHtml, additionalCc, additionalBcc, attachmentUris, directAttachments | Forward an email |
| `forward-message-with-full-thread` | **messageId** (required), additionalTo, introComment, preferHtml, additionalCc, additionalBcc, includeOriginalNonInlineAttachments | Forward with full conversation |
| `get-attachments` | **messageId** (required) | List email attachments |
| `download-attachment` | **messageId**, **attachmentId** (required) | Download an attachment |
| `add-draft-attachments` | **messageId** (required) | Add attachments to draft |
| `upload-attachment` | **messageId** (required) | Upload attachment to email |
| `upload-large-attachment` | **messageId** (required), localFile, fileName, contentBase64, contentType | Upload a 3-150 MB attachment to a draft. Use `localFile=/path` (CLI base64-encodes it; fileName/contentType default from the file) |
| `delete-attachment` | **messageId**, **attachmentId** (required) | Delete an attachment |

### calendar — Outlook Calendar (13 actions)
| Action | Parameters | Description |
|--------|-----------|-------------|
| `list-events` | startDateTime, endDateTime, meetingTitle, attendeeEmails, timeZone, top, orderby, select | List calendar events (master events for recurring) |
| `list-calendar-view` | userIdentifier, startDateTime, endDateTime, subject, timeZone, top, orderby, select | List events in date range (expands recurring) |
| `create-event` | **subject**, **attendeeEmails**, **startDateTime**, **endDateTime** (required), bodyContent, bodyContentType, isOnlineMeeting, onlineMeetingProvider, location, timeZone, allowNewTimeProposals, recurrence, importance, sensitivity, showAs, responseRequested | Create a new event |
| `update-event` | **eventId** (required), subject, startDateTime, endDateTime, timeZone, attendeesToAdd, attendeesToRemove, body, location, importance, sensitivity, showAs, recurrence, responseRequested | Update an existing event |
| `delete-event-by-id` | **eventId** (required) | Delete a calendar event |
| `accept-event` | **eventId** (required), comment, sendResponse | Accept a meeting invite |
| `decline-event` | **eventId** (required), comment, sendResponse | Decline a meeting invite |
| `tentatively-accept-event` | **eventId** (required), comment, sendResponse | Tentatively accept a meeting |
| `cancel-event` | **eventId** (required), comment | Cancel a meeting you organized |
| `forward-event` | **eventId**, **recipientEmails** (required), comment | Forward an event |
| `find-meeting-times` | userIdentifier, attendeeEmails, meetingDuration, startDateTime, endDateTime, timeZone, maxCandidates, isOrganizerOptional, returnSuggestionReasons, minimumAttendeePercentage | Find available meeting slots |
| `get-rooms` | *(none)* | Get available meeting rooms |
| `get-user-date-and-time-zone-settings` | userIdentifier | Get user timezone settings |

### me — User Profile (5 actions)
| Action | Parameters | Description |
|--------|-----------|-------------|
| `get-my-details` | select, expand | Get current user's profile |
| `get-user-details` | **userIdentifier** (required, UPN/GUID), select, expand | Get another user's profile by UPN or object ID |
| `get-multiple-users-details` | **searchValues** (JSON array, required), propertyToSearchBy, select, expand, top, orderby | Search for multiple users by name, title, office, etc. |
| `get-manager-details` | **userId** (UPN/GUID, required), select | Get manager's profile |
| `get-direct-reports-details` | **userId** (UPN/GUID, required), select | Get direct reports' profiles |

For org/person lookup workflows, prefer the `who` service below. It accepts names and aliases directly and returns org fields such as manager alias, org size, org level, management chain, cost center/department, and reporting metrics.

### who — Org & Person Lookup (10 actions, requires m365 0.1.12+)
| Action | Parameters | Description |
|--------|-----------|-------------|
| `lookup-employee` | **name_or_alias** (required), exact_match | Look up employees by display name or alias |
| `direct-reports` | **alias** (required), limit | Get direct reports for an employee |
| `all-reports` | **alias** (required), limit, name, title, cost_center, office, is_manager | Find all direct and indirect reports for an employee |
| `find-employees` | name, title, cost_center, office, is_manager, exact_match, limit | Find employees across the organization by criteria |
| `span-of-control` | **alias** (required) | Get span of control metrics for an employee |
| `org-depth` | **alias** (required) | Get organizational depth metrics for an employee |
| `count-all-reports` | **alias** (required), name, title, cost_center, office, is_manager | Count all direct and indirect reports for an employee |
| `count-employees` | name, title, cost_center, office, is_manager, exact_match | Count employees across the organization by criteria |
| `profile-photo` | **alias** (required) | Get the profile photo URL for an employee |
| `batch-profile-photos` | **aliases** (JSON array, required) | Get profile photo URLs for multiple employees |

### files — OneDrive & SharePoint Files (18 actions)
| Action | Parameters | Description |
|--------|-----------|-------------|
| `find-site` | searchQuery, pageCursor | Find SharePoint sites (omit query to list top 20; page with `pageCursor`) |
| `list-document-libraries` | siteId, pageCursor | List document libraries (drives) in a site |
| `get-default-document-library` | siteId | Get the default document library in a site |
| `get-folder-children` | **documentLibraryId** (required), parentFolderId, pageCursor | List files/folders in a folder, 20 per page; pass the response's `nextPageCursor` back as `pageCursor` for the next page |
| `find-file-or-folder` | **searchQuery** (required), pageCursor | Search files/folders across all accessible sites |
| `get-file-or-folder-metadata` | **documentLibraryId**, **fileOrFolderId** (required) | Get file/folder metadata |
| `get-file-or-folder-metadata-by-url` | **fileOrFolderUrl** (required) | Get metadata from a sharing URL |
| `read-small-text-file` | **documentLibraryId**, **fileId** (required) | Read a text file (<5MB) |
| `read-small-binary-file` | **documentLibraryId**, **fileId** (required) | Read a binary file (<5MB) as base64 |
| `create-small-text-file` | **documentLibraryId**, **filename**, **contentText** (required), parentfolderId | Create a text file (<5MB) |
| `create-small-binary-file` | **documentLibraryId**, **filename**, **base64Content** (required), parentfolderId | Create a binary file (<5MB) |
| `upload-file-from-url` | **sourceUrl**, **destinationDocumentLibraryId** (required), destinationFolderId, filename | Upload file from SharePoint/OneDrive URL |
| `create-folder` | **documentLibraryId**, **folderName** (required), parentFolderId | Create a new folder |
| `delete-file-or-folder` | **documentLibraryId**, **fileOrFolderId** (required), etag | Delete a file or folder |
| `rename-file-or-folder` | **documentLibraryId**, **fileOrFolderId**, **newFileOrFolderName** (required), etag | Rename a file or folder |
| `move-file-or-folder` | **sourcedoclibid**, **sourcefileid**, **destdoclibid**, **destfolderid** (required), newfilename | Move file/folder (async, cross-drive) |
| `copy-file-or-folder` | **sourcedoclibid**, **sourcefileid**, **destdoclibid**, **destfolderid** (required), newfilename | Copy file/folder (async, cross-drive) |
| `check-operation-status` | **operationToken** (required) | Check status of async copy/move operation |

## Favorites System

The CLI has a local favorites store (`m365 fav`) that caches frequently-used IDs for contacts, chats, channels, and sites. **Always check favorites first** — it eliminates multi-step ID lookups.

### Favorites commands
```bash
m365 fav list --json          # List all favorites (contacts, chats, channels, sites)
m365 fav get <query> --json   # Search favorites by alias, name, or other fields
m365 fav add <type> ...       # Add a favorite
m365 fav remove <alias>       # Remove a favorite
m365 fav sync                 # Sync favorites with OneDrive backup
```

### Favorite entry types and stored fields
| Type | Key Fields | Used For |
|------|-----------|----------|
| contact | alias, upn, name, user_id, **chat_id** | Direct messaging, user lookup |
| chat | alias, **chat_id**, topic | Group chat access |
| channel | alias, **team_id**, **channel_id**, team_name, channel_name | Channel messaging |
| site | alias, **site_id**, site_name | SharePoint file operations |

## Common Workflows

### Favorites-first: the fast path

**IMPORTANT:** Before any operation that needs an ID (chatId, teamId, channelId, siteId, userId), check favorites first with `m365 fav get <name> --json`. This gives you the ID instantly, skipping multi-step lookups.

#### Send a message to a favorite contact (1 step instead of 3)
```bash
# Old way: get-my-details → create-chat → post-message (3 API calls)
# Fast way: fav already has chat_id
m365 fav get alex --json
# → Returns chat_id directly, then:
m365 teams post-message chatId="<chat_id-from-fav>" content="Hey!" --json
```

#### Send a message with @mentions
```bash
# mentions is a JSON array: each entry has displayName, id (user GUID), and type (user|team|channel|app)
# In content, write @DisplayName where you want the mention — the server auto-replaces it with Teams mention markup
m365 teams post-message \
  chatId="19:xxx@thread.v2" \
  content="Hey @Sarah please review this" \
  mentions='[{"displayName":"Sarah","id":"a62b9438-73dc-4583-848f-d894035eb0c8","type":"user"}]' --json

# Multiple mentions
m365 teams post-message \
  chatId="19:xxx@thread.v2" \
  content="@Alice and @Bob can you take a look?" \
  mentions='[{"displayName":"Alice","id":"<alice-guid>","type":"user"},{"displayName":"Bob","id":"<bob-guid>","type":"user"}]' --json
```

#### Read messages from a favorite chat
```bash
m365 fav get project-alpha --json
# → Returns chat_id, then:
m365 teams list-chat-messages-all chatId="<chat_id>" range=2h --json
```

#### Post to a favorite channel
```bash
m365 fav get design-review --json
# → Returns team_id + channel_id, then:
m365 teams post-channel-message teamId="<team_id>" channelId="<channel_id>" content="Update..." --json
```

#### Browse files on a favorite site
```bash
m365 fav get marketing --json
# → Returns site_id, then:
m365 files list-document-libraries siteId="<site_id>" --json
```

#### Look up a favorite contact's profile
```bash
m365 fav get alex --json
# → Returns alias/upn. Prefer alias with who for org/person data:
m365 who lookup-employee name_or_alias="<alias>" --json
```

### Message summarization

Summarize messages from a specific chat/person or across all favorites.

#### Summarize a specific chat or person
```bash
# 1. Get the chat_id from favorites
m365 fav get <alias> --json

# 2. Fetch all messages within a time range (handles pagination automatically)
m365 teams list-chat-messages-all chatId="<chat_id>" range=2h --json

# 3. Summarize the returned messages
```

#### Summarize all favorite chats and channels
```bash
# 1. List all favorites
m365 fav list --json
# Filter for type=chat and type=channel entries

# 2. For each favorite CHAT — fetch all messages in time range
m365 teams list-chat-messages-all chatId="<chat_id>" range=2h --json

# 3. For each favorite CHANNEL — fetch messages then filter locally
#    NOTE: Channel messages do NOT support $filter. Fetch with top= and
#    filter by createdDateTime/lastModifiedDateTime in your code.
m365 teams list-channel-messages teamId="<team_id>" channelId="<channel_id>" \
  top=50 --json
# Then filter messages where createdDateTime >= start-time in code

# 4. Aggregate and summarize all messages
```

### Other common workflows

#### Get your user ID (needed for some operations)
```bash
m365 me get-my-details --json
# Extract userId from the JSON response
```

#### Look up employees and org structure
```bash
# Prefer who for org/person questions.
m365 who lookup-employee name_or_alias="Feng Sun" --json
m365 who direct-reports alias=sunfeng limit=20 --json
m365 who all-reports alias=sunfeng cost_center=MSAI --json
m365 who count-all-reports alias=sunfeng cost_center=MSAI --json
m365 who find-employees title="Principal" office=Redmond limit=20 --json
m365 who span-of-control alias=jietong --json
m365 who org-depth alias=jietong --json
m365 who profile-photo alias=jietong --json
m365 who batch-profile-photos aliases='["jietong","qizhang"]' --json
```

#### Search Teams messages
```bash
# Natural language search
m365 teams search-teams-messages message="conversations about hackathon" --json

# KQL structured search (exact keywords, sender, date ranges)
m365 teams search-team-messages-query-parameters queryString="from:john@contoso.com AND budget" --json
m365 teams search-team-messages-query-parameters queryString="project update sent>=2025-06-01" size=10 --json
```

#### List and manage chats
```bash
# List recent chats
m365 teams list-chats --json

# Filter by topic or member
m365 teams list-chats topic="standup" --json
m365 teams list-chats memberUpns='["user@contoso.com"]' --json

```

Unfiltered `list-chats` returns only the ~50 most recent chats, and ListChats has no paging cursor. When the result has `hasMoreResults: true`, narrow with `topic=` or `memberUpns=` (filters scan up to 200 chats). Avoid `fetchAllPages=true`: on accounts with many chats it times out with HTTP 504 after about 2 minutes.

#### Get channel message replies
```bash
m365 teams list-channel-message-replies teamId="<GUID>" channelId="<ID>" messageId="<ID>" maxReplies=10 --json
```

#### Rich message formatting reference
```bash
m365 teams get-rich-message-formats --json
```

#### Find or create a chat
```bash
# create-chat is idempotent — returns existing chat if one exists
m365 teams create-chat chatType=oneOnOne members_upns='["person@contoso.com"]' --json
```

#### Search and read emails
```bash
# Natural language search (slower, ~30s)
m365 mail search-messages message="emails from manager about quarterly review" --json

# OData query search (faster, deterministic — prefer when expressible)
m365 mail search-messages-query-parameters queryParameters='?$filter=isRead eq false&$top=25' --json
m365 mail search-messages-query-parameters queryParameters='?$search="from:alice subject:budget"' --json

m365 mail get-message id="AAMkADA..." --json
m365 mail get-message id="AAMkADA..." preferHtml=true --json
```

#### Reply to emails
```bash
# Create reply draft (default)
m365 mail reply-to-message id="AAMkADA..." comment="Thanks for the update" --json

# Send reply immediately
m365 mail reply-to-message id="AAMkADA..." comment="Thanks!" sendImmediately=true --json

# Reply all immediately
m365 mail reply-all-to-message id="AAMkADA..." comment="Noted" sendImmediately=true --json

# Reply with full thread, send immediately
m365 mail reply-with-full-thread messageId="AAMkADA..." introComment="See below" sendImmediately=true --json
```

#### Manage calendar
```bash
m365 calendar list-events startDateTime=2026-03-21T00:00:00 endDateTime=2026-03-22T00:00:00 --json
m365 calendar list-calendar-view startDateTime=2026-03-21 endDateTime=2026-03-28 --json
m365 calendar list-events meetingTitle="standup" --json
m365 calendar find-meeting-times attendeeEmails='["user@contoso.com"]' meetingDuration=PT30M --json

# timeZone accepts Windows ("China Standard Time") or IANA ("Asia/Shanghai") names; naive times are read in that zone.
# Omit timeZone to use your mailbox time zone, or pass an explicit offset (2026-03-21T10:00:00+08:00).
m365 calendar create-event subject="Sync" attendeeEmails='[]' startDateTime=2026-03-21T10:00:00 endDateTime=2026-03-21T10:30:00 timeZone="China Standard Time" --json
```

#### Get user info
```bash
# Prefer who for org/person queries.
m365 who lookup-employee name_or_alias="user alias or display name" --json
m365 who direct-reports alias="<alias>" --json

# Use me when you specifically need raw Graph profile fields by UPN/GUID.
m365 me get-my-details --json
m365 me get-user-details userIdentifier="user@contoso.com" --json
```

#### OneDrive/SharePoint files
```bash
# Find a site (returns siteId in Graph format: "hostname,siteCollectionId,webId")
m365 files find-site searchQuery="Team Site" --json

# List document libraries (IMPORTANT: siteId must be full Graph format, NOT a URL)
m365 files list-document-libraries siteId="<site-id>" --json

# Browse, search, read files
m365 files get-folder-children documentLibraryId="<drive-id>" --json
# Next page: pass the previous response's nextPageCursor
m365 files get-folder-children documentLibraryId="<drive-id>" pageCursor="<nextPageCursor>" --json
m365 files find-file-or-folder searchQuery="quarterly report" --json
m365 files read-small-text-file documentLibraryId="<drive-id>" fileId="<file-id>" --json

# OneDrive for Business: use find-file-or-folder to discover your driveId
# (find-site does NOT return personal OneDrive)
m365 files find-file-or-folder searchQuery="<any-file>" --json
# → parentReference.driveId in results = your OneDrive documentLibraryId
```

## Email Attachments

`send-email-with-attachments` supports three attachment methods:

| Parameter | Use For | Example |
|-----------|---------|---------|
| `localFiles` | **Local files** (recommended) — auto-reads and base64-encodes | `localFiles='["/path/to/report.pptx"]'` |
| `directAttachments` | Inline base64 content (PascalCase keys) | `directAttachments='[{"FileName":"doc.txt","ContentBase64":"SGVsbG8=","ContentType":"text/plain"}]'` |
| `attachmentUris` | M365 file URIs (OneDrive/SharePoint) | `attachmentUris='["https://..."]'` |

**Use `localFiles` for local file attachments** — it handles base64 encoding and MIME type detection automatically. Max ~3.7MB per file (base64 expands to ~5MB limit).

```bash
# Send with a local file attachment
m365 mail send-email-with-attachments to='["user@contoso.com"]' \
  subject="Report" body="See attached" \
  localFiles='["/path/to/report.pptx"]' --json
```

For larger files (3-150 MB), create a draft and attach with `upload-large-attachment localFile=`. Base64 for files this size is too long to pass on the command line:

```bash
m365 mail upload-large-attachment messageId="<draft-id>" localFile="/path/to/big-deck.pptx" --json
```

## Important Notes

- **Always use `--json`** when calling from scripts or as an agent — this gives structured JSON output
- **Arguments are key=value pairs** — no `--` prefix for action arguments
- **JSON values** can be passed with single quotes: `attendees='["a@m.com"]'`
- **Stdin support**: pipe JSON via `--stdin` for complex payloads
- **Parameter names are camelCase** — match exactly as shown (e.g. `userUpns`, `chatId`, `startDateTime`)
- If a command fails with "Not logged in", run `m365 login` first
- Use `m365 <service> <action> --help` to see detailed parameters for any listed action
- Use `m365 <service> --help` to see the visible actions for a service

## Error Handling

- **"Not logged in"** → Run `m365 login`
- **HTTP 401** → Token expired, the CLI will auto-refresh. If it persists, run `m365 login`
- **HTTP 403** → Check that your account has the required license
- **HTTP 504** → Server timeout, try again or reduce result set (use `top` parameter). For `list-chats fetchAllPages=true`, drop `fetchAllPages` and filter by `topic`/`memberUpns` instead
- **`Tool '<Name>' not found` or MCP schema errors** → The backend MCP server likely changed; update the CLI binary and the installed `m365-cli` skill, then restart the agent if needed
- **"Unknown action"** → Run `m365 <service> --help` to see valid actions
- **"Missing required parameter"** → Run `m365 <service> <action> --help` to see required parameters
