<p align="center">
  <img src=".github/assets/banner.webp" alt="Microsoft 365 MCP Worker: a central chip connected by circuit traces to the blocks around it" width="100%">
</p>

<p align="center">
  <strong>Microsoft 365 for AI assistants, signed in as the person using it.</strong><br>
  A community MCP server for Microsoft Graph on your own Cloudflare Worker: one endpoint for everyone, a separate one for administrators.
</p>

<p align="center">
  <a href="#how-it-works">How it works</a> ·
  <a href="#deploy">Deploy</a> ·
  <a href="#connect-a-client">Connect</a> ·
  <a href="#how-the-assistant-sees-the-tools">Tools</a> ·
  <a href="#permissions">Permissions</a> ·
  <a href="#security">Security</a> ·
  <a href="#settings">Settings</a> ·
  <a href="#development">Development</a> ·
  <a href="#status-and-limits">Status</a> ·
  <a href="#ai-disclosure">AI disclosure</a>
</p>

---

- **Two endpoints, two Entra apps**: `/mcp` is Microsoft 365 for everyone (mail, calendar, files, SharePoint sites, Teams, people). `/admin/mcp` is tenant administration (users, groups, roles, devices, Intune, logs, security). Each signs in through its own Entra app registration, so a token issued to a regular user can never carry administrator permissions.
- **Everyone signs in as themselves**: every call is made with the signed-in person's own Microsoft Graph token. Microsoft 365 applies their mailbox, their file access and their roles. The Worker has no access of its own.
- **Each person chooses what their connection may do**: the sign-in page lists features such as "Outlook mail: send". Only reading is ticked to begin with.
- **Small footprint**: 171 tools, but the assistant is given three per endpoint (find, describe, call), about 2 KiB, and looks up the rest as it needs them.
- **Every tool has a risk rating**: low, medium, high or critical, by the worst a misled assistant could do with it. People see it when they choose features, the assistant sees it with every tool and is told to check with the user before anything high or critical.
- **Admin tools are read-only until you say otherwise**: the shipped `permissions.json` enables all 63 everyday tools and the 55 read-only admin tools. Nothing that changes the tenant runs until you allow it.
- **Fails closed**: a missing secret or an invalid policy stops the server instead of running it open.

> [!NOTE]
> Not affiliated with or endorsed by Microsoft or Anthropic. This is version 0.1. Read [Status and limits](#status-and-limits) before relying on it.

## How it works

An MCP client (Claude, ChatGPT, Cursor, VS Code and others) connects to one of
the Worker's two addresses. The Worker shows a page where the person ticks what
the connection may do, then sends them to Microsoft to sign in with their own
account. From then on the Worker makes every call to Microsoft Graph with that
person's token.

Three things then decide whether a tool call happens, and all three must agree:

1. **`permissions.json`**, set by whoever runs the server: which tools exist at all.
2. **The features ticked at sign-in**, set by each person: what their own connection may do.
3. **Microsoft 365 itself**: the permissions granted to the Entra app, and the signed-in account's own rights.

Hiding a tool from the assistant is only a convenience. The control is the
check that runs on every call.

### Why two app registrations

A Microsoft Entra access token carries every Graph permission that has been
consented for the app it was issued to. With a single app holding both
`Mail.Read` and `User.ReadWrite.All`, every employee's token would carry the
administrator permissions too, and only the account's own role would stand
between a prompt-injected assistant and the directory. So the two endpoints
use two apps:

| | Microsoft 365 | Microsoft 365 Admin |
|---|---|---|
| MCP address | `https://<your-worker>/mcp` | `https://<your-worker>/admin/mcp` |
| Entra app | `MS365_CLIENT_ID` | `MS365_ADMIN_CLIENT_ID` (optional) |
| Who | Everyone in the tenant | Administrators |
| Graph permissions | The person's own mail, calendar, files, Teams | Directory, devices, Intune, logs, security |
| Default policy | Every tool | Read-only tools |
| Tools the assistant sees | `m365_find_tools`, `m365_describe_tool`, `m365_call_tool` | `m365_admin_find_tools`, `m365_admin_describe_tool`, `m365_admin_call_tool` |

A token issued for one endpoint is refused at the other, and each endpoint
knows only its own tools. Without the admin app's settings the admin endpoint
does not exist. You can restrict the admin app to named people in Entra
(**Enterprise applications → Properties → Assignment required**), and by
default the Worker also refuses the admin sign-in of any account that holds no
Entra administrator role.

An administrator who wants both connects to both addresses, as two connectors.

## Deploy

<!-- The repository must be public for the button to work. -->
[![Deploy to Cloudflare](https://deploy.workers.cloudflare.com/button)](https://deploy.workers.cloudflare.com/?url=https://github.com/winter/microsoft-365-mcp-worker)

### 1. Register the "Microsoft 365" app

In the [Microsoft Entra admin centre](https://entra.microsoft.com), go to
**App registrations → New registration**:

| Setting | Value |
|---|---|
| Name | For example `Microsoft 365 MCP`. People see this name when they sign in. |
| Supported account types | **Accounts in this organizational directory only** (single tenant) |
| Redirect URI | Platform **Web**, `https://<your-worker>/callback`. If you do not know the Worker's address yet, enter `https://localhost/callback` and correct it in step 4. |

Then, on the new app:

1. **Overview**: copy the **Application (client) ID** and the **Directory (tenant) ID**.
2. **Certificates & secrets → New client secret**: copy the secret's **Value** (not its ID). Entra shows it once. Note when it expires.
3. **API permissions → Add a permission → Microsoft Graph → Delegated permissions**: add the list below, then choose **Grant admin consent**.

```text
Calendars.Read            Calendars.Read.Shared     Calendars.ReadWrite
Channel.ReadBasic.All     ChannelMessage.Read.All   ChannelMessage.Send
Chat.Create               Chat.Read                 ChatMessage.Send
Files.Read.All            Files.ReadWrite.All       Mail.Read
Mail.ReadWrite            Mail.Send                 MailboxSettings.Read
MailboxSettings.ReadWrite People.Read               Sites.Manage.All
Sites.Read.All            Sites.ReadWrite.All       Team.ReadBasic.All
User.Read                 User.ReadBasic.All        offline_access
openid                    profile
```

The `sites` tools also edit a site's left-hand menu, which Microsoft Graph
cannot reach. For those, also add **API permissions → Add a permission →
SharePoint → Delegated permissions → `AllSites.Manage`**, and grant admin
consent. See [SharePoint sites](#sharepoint-sites).

These are all *delegated* permissions: they let the app act as the signed-in
person, within that person's own access, and never on its own. Leave out the
ones for features you do not want: a tool whose permission is missing is
refused by Microsoft Graph with a clear message, and nothing else breaks.
`npm run entra` prints the exact list for your `permissions.json`.

### 2. Register the "Microsoft 365 Admin" app (optional)

Skip this and the server has no admin endpoint. Otherwise repeat step 1 as a
**second, separate** app registration, for example `Microsoft 365 MCP Admin`,
with the same redirect URI and these delegated permissions:

```text
Application.Read.All                     AuditLog.Read.All
Device.Read.All                          DeviceManagementApps.Read.All
DeviceManagementConfiguration.Read.All   DeviceManagementManagedDevices.Read.All
Directory.Read.All                       Domain.Read.All
Group.Read.All                           GroupMember.Read.All
IdentityRiskEvent.Read.All               IdentityRiskyUser.Read.All
Organization.Read.All                    Policy.Read.All
Reports.Read.All                         RoleManagement.Read.Directory
SecurityAlert.Read.All                   SecurityEvents.Read.All
SecurityIncident.Read.All                ServiceHealth.Read.All
ServiceMessage.Read.All                  ThreatHunting.Read.All
User.Read                                User.Read.All
UserAuthenticationMethod.Read.All
offline_access                           openid                    profile
```

That is the read-only set the shipped policy needs. Add these only if you
enable the matching tools in `permissions.json`:

| Permission | For |
|---|---|
| `User.ReadWrite.All` | Creating, updating, deleting, restoring, enabling and disabling users; licences; revoking sessions |
| `User-PasswordProfile.ReadWrite.All` | `users_reset_password` |
| `Group.ReadWrite.All`, `GroupMember.ReadWrite.All` | Creating, changing and deleting groups and their members |
| `RoleManagement.ReadWrite.Directory` | `roles_assign`, `roles_remove_assignment` |
| `DeviceManagementManagedDevices.PrivilegedOperations.All` | Intune sync, reboot, lock, retire, wipe |
| `Directory.AccessAsUser.All` | `devices_set_enabled`, `devices_delete`. Broad: see [Status and limits](#status-and-limits). |
| `IdentityRiskyUser.ReadWrite.All` | Confirming or dismissing user risk |
| `SecurityAlert.ReadWrite.All`, `SecurityIncident.ReadWrite.All` | Updating alerts and incidents |

Then restrict who can use it: **Enterprise applications → your admin app →
Properties → Assignment required? Yes**, and add your administrators under
**Users and groups**.

### 3. Click the button and fill in the form

| Field | Value |
|---|---|
| `MS365_TENANT_ID` | Directory (tenant) ID from step 1. Only accounts from this tenant can sign in. |
| `MS365_CLIENT_ID`, `MS365_CLIENT_SECRET` | From step 1 |
| `MS365_ADMIN_CLIENT_ID`, `MS365_ADMIN_CLIENT_SECRET` | From step 2, or leave both empty |
| `MS365_CONSENT_MODE` | Leave `preapproved` |
| `ADMIN_REQUIRE_DIRECTORY_ROLE` | Leave `true` |
| `READ_ONLY` | Leave `false`, or set `true` to block every change on both endpoints whatever `permissions.json` says |
| `TOOL_MODE` | Leave `compact` |

Cloudflare copies this repository into your GitHub or GitLab account, creates
the storage the server needs, and deploys it. When it finishes, open the
Worker's address. The page either tells you where to point your MCP client or
lists the settings that are still wrong, by name and never by value.

### 4. Tell Entra where your Worker is

The Worker's page shows the redirect URI it needs,
`https://<your-worker>/callback`. Check that exact address is saved under
**Authentication → Web → Redirect URIs** on both app registrations. If you put
the Worker on a custom domain later, add that domain's `/callback` as well.

<details>
<summary><strong>Prefer to deploy from your own machine?</strong></summary>

```bash
npm install
```

```bash
npx wrangler secret put MS365_TENANT_ID
```

```bash
npx wrangler secret put MS365_CLIENT_ID
```

```bash
npx wrangler secret put MS365_CLIENT_SECRET
```

```bash
npm run deploy
```

Add `MS365_ADMIN_CLIENT_ID` and `MS365_ADMIN_CLIENT_SECRET` the same way for
the admin endpoint.

</details>

## Connect a client

| Connection | MCP address |
|---|---|
| Microsoft 365 | `https://<your-worker>/mcp` |
| Microsoft 365 Admin | `https://<your-worker>/admin/mcp` |

Clients find the sign-in on their own, and it is the same for all of them:

1. The client opens a page on your Worker. It names the client, shows where access will be sent, and lists the features the connection can have, each with how many tools it covers and the highest [risk](#risk-ratings) among them. Only the *read* features are ticked. Tick more if you want the assistant to draft, send, change or delete.
2. Choose **Continue to Microsoft** and sign in with your own work account.
3. Microsoft sends you back to the Worker, and the client is connected.

The client then works as you, with the features you ticked: never more than
`permissions.json` enables, and only what Microsoft 365 allows your account.
To change what a connection may do, disconnect and connect again. A sign-in
lasts 30 days.

### Claude

1. Go to [claude.ai/plugins](https://claude.ai/plugins), choose **Add**, then **Custom connector**.
2. Enter `https://<your-worker>/mcp` and choose **Continue**.
3. Leave the sign-in method as **OAuth**, which Claude detects, and choose **Add**.
4. Complete the sign-in that opens.

Administrators add `https://<your-worker>/admin/mcp` the same way, as a second
connector. In a Team or Enterprise workspace an owner adds the connectors once
and each member signs in for themselves.

### Claude Code

```bash
claude mcp add --transport http microsoft-365 https://<your-worker>/mcp
```

```bash
claude mcp add --transport http microsoft-365-admin https://<your-worker>/admin/mcp
```

### ChatGPT

1. In ChatGPT on the web, go to [chatgpt.com/plugins](https://chatgpt.com/plugins), choose **+**, then **Add custom MCP server**.
2. Enter a name, such as `Microsoft 365`, and under **Connection** enter `https://<your-worker>/mcp`.
3. Choose **OAuth** for authentication.
4. Tick **I understand and want to continue**, then choose **Create as a plugin**.
5. Complete the sign-in that opens.

### Codex

```bash
codex mcp add microsoft-365 --url https://<your-worker>/mcp
```

```bash
codex mcp login microsoft-365
```

### Other clients

Cursor, VS Code and most other clients take the MCP address as a remote HTTP
server and start the sign-in on their own. A script or a client that cannot
open a browser cannot connect: every connection is a person's own sign-in.

### Check the connection

Ask the assistant what it can do in Microsoft 365. It calls `m365_find_tools`,
which reports who is signed in, which features the connection has and what
that leaves available.

## How the assistant sees the tools

Listing every tool up front would cost an assistant about 66 KiB of context on
the everyday endpoint and 48 KiB on the admin one, before it did anything. So
by default each endpoint lists three tools, about 2 KiB:

| Tool | What it does |
|---|---|
| `m365_find_tools` | Searches the tools this connection may use, by words, category or access class. With no arguments it gives an overview and says who is signed in. |
| `m365_describe_tool` | Returns one tool's full arguments. |
| `m365_call_tool` | Runs a tool by name. |

The admin endpoint's are `m365_admin_find_tools`, `m365_admin_describe_tool`
and `m365_admin_call_tool`, so a client connected to both can tell them apart.

A typical exchange is one search, then the call. Search results already show
each tool's arguments. The search copes with other names for things ("out of
office", "failed logins", "sharepoint"), word forms and typos, and it tells
the assistant when a matching tool exists but is switched off or was not
ticked at sign-in, so it can say why it cannot do something.

Results are kept small too: lists ask Graph only for the useful properties,
mail and Teams bodies come back as text rather than HTML, Graph's bookkeeping
fields are removed, and a long answer is cut at an item boundary with a note.
Lists are paged with `nextCursor`.

> [!TIP]
> Set `TOOL_MODE` to `full` to list every available tool individually, for
> clients that load tool definitions on demand or want per-tool approval.

The trade-off of compact mode: your MCP client sees one generic call tool, so
it cannot ask for your approval per Microsoft 365 tool. The server marks that
tool read-only when the connection can change nothing, and destructive
otherwise.

### What is covered

[docs/TOOLS.md](docs/TOOLS.md) lists every tool with its category, access
class and the Graph permission it needs.

| Endpoint | Category | Tools |
|---|---|---|
| Microsoft 365 | `mail` | Search, read, threads, attachments, drafts, send, reply, forward, categories, folders, inbox rules, automatic replies, move to Deleted Items and back |
| | `calendar` | List and search events, availability, meeting time suggestions, create, update, respond, delete |
| | `files` | Search OneDrive and SharePoint, browse, read (text, Word, Excel, PowerPoint), upload (in the call, or from the client's own shell), build a file from parts, update, folders, move, rename, copy, recycle, version history (list, read and restore earlier versions) |
| | `sites` | On the SharePoint sites you allow: native pages and news posts (read, create, change, publish, delete), the home page, the left-hand menu (read, add, change, reorder, remove links), lists (read, add, change and delete items, create lists, add columns), and the recycle bin (list, restore) |
| | `teams` | Teams, channels, chats, messages, message search, start a chat, send and reply with @mentions |
| | `people` | Your profile, people you work with, the directory |
| Microsoft 365 Admin | `users`, `groups`, `roles`, `tenant` | Users and their sign-in methods, licences, groups, role assignments, domains |
| | `devices`, `intune` | Directory devices, managed devices, compliance, configuration, apps, remote actions |
| | `apps`, `policies` | App registrations, enterprise apps and their grants, Conditional Access, authentication policies |
| | `audit`, `security`, `service`, `reports` | Sign-in and audit logs, alerts, incidents, risky users, secure score, advanced hunting, service health, usage reports |
| | `graph` | `graph_get`: a read-only GET on any Graph path, for what no named tool covers |

**Uploading files.** `files_upload` takes the file's content as a tool
argument, so the assistant has to write out every byte: a 45 KB page costs
minutes and tens of thousands of tokens, and a binary file more, as base64.
An assistant with a shell and the file on disk, such as Claude Code, can use
`files_create_upload_session` instead. The server asks Microsoft 365 for an
upload address, and the shell sends the file there with `curl`, so the
content never passes through the assistant. That shell must be able to reach
your SharePoint host, such as `contoso.sharepoint.com` (or
`contoso-my.sharepoint.com` for OneDrive): in a sandbox with a network
allowlist, add it. Where it cannot, `files_compose` keeps calls small another
way. It builds a file from text and from files already in SharePoint, so a
block stored once, such as the styles every page shares, is not sent again
with each page.

<details>
<summary><strong>Compared with Claude's built-in Microsoft 365 connector</strong></summary>

The everyday endpoint aims to cover the same ground, with different tool
names and Outlook's own vocabulary (categories and rules, not labels and
filters).

| Claude connector | Here |
|---|---|
| `outlook_email_search`, `read_resource` | `mail_search`, `mail_get_message`, `mail_list_thread`, `mail_get_attachment` |
| `outlook_create_draft`, `…_reply_draft`, `…_reply_all_draft`, `outlook_update_draft`, `outlook_send_draft`, `outlook_delete_draft` | `mail_create_draft`, `mail_create_reply_draft`, `mail_update_draft`, `mail_send_draft`, `mail_trash_messages` |
| `outlook_send_mail`, `outlook_forward_mail` | `mail_send`, `mail_reply`, `mail_forward` |
| `outlook_create_label`, `…_update_label`, `…_delete_label`, `outlook_modify_labels`, `…_batch_modify_labels`, `…_modify_thread_labels` | `mail_create_category`, `mail_update_category`, `mail_delete_category`, `mail_update_messages` |
| `outlook_create_filter`, `outlook_delete_filter` | `mail_list_rules`, `mail_create_rule`, `mail_delete_rule` |
| `outlook_set_vacation` | `mail_get_automatic_replies`, `mail_set_automatic_replies` |
| `outlook_trash_thread`, `outlook_untrash_thread`, `outlook_batch_delete_messages` | `mail_trash_thread`, `mail_restore_messages`, `mail_trash_messages` |
| `outlook_calendar_search`, `outlook_create_event`, `…_update_event`, `…_delete_event`, `outlook_respond_to_event` | `calendar_list_events`, `calendar_get_event`, `calendar_create_event`, `calendar_update_event`, `calendar_delete_event`, `calendar_respond_to_event` |
| `outlook_find_available_time`, `find_meeting_availability` | `calendar_get_schedule`, `calendar_find_meeting_times` |
| `sharepoint_search`, `sharepoint_folder_search`, `read_resource` | `files_search`, `files_search_sites`, `files_list_drives`, `files_list_children`, `files_get_item`, `files_read` |
| `sharepoint_upload_file`, `…_update_file`, `…_create_folder`, `…_move_item`, `…_rename_item`, `…_copy_item`, `…_delete_item` | `files_upload`, `files_create_upload_session`, `files_compose`, `files_update_content`, `files_create_folder`, `files_move`, `files_copy`, `files_delete` |
| `teams_list_teams`, `…_list_channels`, `…_list_channel_messages`, `teams_list_chats`, `chat_message_search` | `teams_list_teams`, `teams_list_channels`, `teams_list_channel_messages`, `teams_list_chats`, `teams_list_chat_messages`, `teams_search_messages` |
| `teams_create_chat`, `teams_send_chat_message`, `teams_send_channel_message`, `teams_reply_channel_message` | `teams_create_chat`, `teams_send_chat_message`, `teams_send_channel_message`, `teams_reply_to_channel_message` |
| `search_people`, `get_me`, `get_granted_scopes` | `people_search`, `people_search_directory`, `people_get_user`, `profile_get_me`, `m365_connection` (and the `m365_find_tools` overview) |

Known gaps are listed under [Status and limits](#status-and-limits).

</details>

## Permissions

### What each person chooses

At sign-in a person ticks *features*: one access class in one category, such
as `mail.read`, `mail.send` or `files.write`. Only the read features start
ticked, whatever the client asked for. The page offers only what
`permissions.json` enables, so a class you switch off cannot be ticked.

Every tool has exactly one access class:

| Class | Meaning | Microsoft 365 | Admin |
|---|---|---:|---:|
| `read` | Look things up. Changes nothing. | 29 | 55 |
| `write` | Create and change things: drafts, events, files, folders, rules; for administrators, users, groups and licences. | 20 | 10 |
| `send` | Send as you: mail, Teams messages, replies to invitations. | 8 | 0 |
| `delete` | Remove things: mail to Deleted Items, files to the recycle bin; for administrators, delete users, groups and devices. | 6 | 3 |
| `execute` | Act on accounts and devices: revoke sessions, block sign-in, reset passwords, assign roles, lock, retire or wipe devices. | 0 | 13 |

### Risk ratings

The access class says what kind of thing a tool does. The risk rating says
how much harm one call could do if the assistant made it by mistake, or
because something it read talked it into it. Two tools of the same class can
be far apart: `mail_create_draft` and `mail_create_rule` are both `write`, but
a rule keeps acting on every new message with nobody watching.

| Risk | Meaning | Microsoft 365 | Admin |
|---|---|---:|---:|
| low | Little harm even if misused: reads settings, structure or what everyone in the organization can see, or makes a small change only you notice and can undo at once. | 26 | 34 |
| medium | Misuse exposes confidential information to the assistant, or causes disruption you or an administrator can undo: reading mail, files, chats, logs or personal data; filing, editing, moving or trashing things; signing someone out. | 23 | 26 |
| high | Misuse reaches other people or is slow or impossible to undo: sending as you, rules and replies that keep acting on their own, deleting shared files, changing other people's accounts, groups, licences, devices or security status. | 14 | 14 |
| critical | Misuse can hand over control of an account or administrator power, switch off a protection, or destroy data beyond recovery. | 0 | 7 |

A rating goes by the worst plausible outcome, not the usual one. Adding
someone to a group is usually harmless, but the same call can exclude them
from a conditional access policy or, for a role-assignable group, make them an
administrator, so `groups_add_members` is critical. The seven critical tools
are `users_reset_password`, `roles_assign`, `groups_add_members`,
`groups_delete`, `devices_delete`, `intune_wipe_device` and
`security_dismiss_user_risk`; all are off in the shipped policy.

Some ratings are above what the access class suggests, because the tool
reaches people or keeps acting on its own: inbox rules, automatic replies,
and calendar events with attendees (invitations go out at once) are `write`
but rated high. Every send tool is high. No read tool is above medium:
reading exposes information to the assistant, but on its own it reaches no
one and changes nothing.

The rating changes nothing about what may be called: `permissions.json` and
the features ticked at sign-in decide that. It is shown:

- on the sign-in page, as the highest risk behind each feature;
- to the assistant, with each tool in search results, descriptions and the full tool list, with the reason for every high or critical rating, and with an instruction to tell the user exactly what a high or critical tool will do, and to whom, before calling it;
- in [docs/TOOLS.md](docs/TOOLS.md), with the reason for every high or critical rating;
- in each audit log line, so you can alert on high and critical calls;
- in `npm run check`, which lists every high and critical tool your `permissions.json` turns on.

All ratings are in one file, [`src/catalog/risk.ts`](src/catalog/risk.ts), so
they can be reviewed together. A tool without a rating stops the deploy.

### SharePoint sites

The `sites` tools work only on the SharePoint sites listed in the
`SHAREPOINT_SITES` setting. A call naming any other site is refused before
anything is sent to Microsoft, whatever the signed-in person could otherwise
reach. With the setting empty, every `sites` call is refused.

```bash
npx wrangler secret put SHAREPOINT_SITES
```

Enter one or more site addresses, separated by commas, such as
`https://contoso.sharepoint.com/sites/IT`. It is stored as a secret, though
it is not one, so that a deploy keeps it and your tenant's address stays
out of the repository. To change it, put it again.

- **Lists** go through Microsoft Graph and need `Sites.Read.All`,
  `Sites.ReadWrite.All` (items) or `Sites.Manage.All` (new lists and columns).
- **Pages** go through Microsoft Graph and need `Sites.Read.All` or
  `Sites.ReadWrite.All`. They are native SharePoint pages made of sections
  of simple HTML (headings, paragraphs, lists, tables, links): styles,
  scripts and images are refused, and the site's own look applies. A new or
  changed page is a draft until it is published. The site's home page
  cannot be deleted.
- **The home page and the recycle bin**, like the menu, are not in Graph and
  go through SharePoint's own REST API: reading needs `AllSites.Read`,
  restoring from the recycle bin `AllSites.Write`, and setting the home page
  `AllSites.Manage` (or, if SharePoint refuses, `AllSites.FullControl`).
- **The left-hand menu** (quick launch) is not in Graph either. The server uses
  SharePoint's own REST API (`/_api/web/navigation`) with a SharePoint token
  it gets from the same sign-in, so nobody signs in again. The app
  registration needs the **SharePoint** delegated permission
  `AllSites.Manage` (reading alone needs only `AllSites.Read`), and the
  person needs at least Design or Manage Lists rights on the site. If
  SharePoint still refuses changes with `AllSites.Manage` granted, grant
  `AllSites.FullControl` instead. `sites_get_navigation` reports which
  SharePoint permissions the sign-in holds there.
- The menu tools refuse what SharePoint does not allow: links go at most two
  levels below a top-level link. A link to an address the parent already
  has is returned rather than added twice. A link outside the SharePoint
  host needs `"external": true`. A link with sub links is removed only with
  `"includeChildren": true`. Removing returns what was removed, and where,
  so it can be put back.
- SharePoint permissions cannot be asked for at sign-in, so in
  `incremental` mode an administrator still has to grant them.

### What the operator allows

`permissions.json` is the policy for everyone. Anything it does not mention is
off. It has one section per endpoint:

```jsonc
{
  "version": 1,
  "user": {
    "categories": {
      "mail": ["read", "write", "send", "delete"],
      "calendar": ["read", "write", "send", "delete"],
      "files": ["read", "write"],              // no deleting files
      "teams": ["read"],                       // read Teams, never post
      "people": ["read"]
    },
    "tools": {
      "mail_create_rule": false                // off, even though mail allows write
    }
  },
  "admin": {
    "categories": {
      "*": ["read"],                           // every admin category: read only
      "users": ["read", "execute"],            // ...but allow acting on accounts
      "graph": "none"                          // no generic Graph reads
    },
    "tools": {
      "users_reset_password": false,           // except resetting passwords
      "intune_sync_device": true               // one tool on, though intune is read only
    }
  }
}
```

The real file is plain JSON, so leave out the comments. Each category takes
`"none"`, `"all"` or a list of access classes; `"*"` is the fallback for
categories you do not list.

What wins, in order:

1. `READ_ONLY=true` turns off everything except `read`, on both endpoints.
2. An entry under `tools`.
3. The tool's category.
4. `categories."*"`, if present.
5. Otherwise the tool is off.

### Changing the policy

Edit `permissions.json` in your copy of the repository and push. Cloudflare
redeploys. Every deploy checks the file first: an unknown tool, category or
access class fails the deploy and suggests the nearest match, so a typo cannot
quietly change what is allowed.

```bash
npm run check
```

```bash
npm run permissions
```

```bash
npm run entra
```

`check` validates the file, `permissions` lists every tool with whether it is
on and why, and `entra` prints the Graph permissions each app registration
needs for the current policy. Editors that understand JSON Schema autocomplete
names from `permissions.schema.json`.

### Consent modes

| `MS365_CONSENT_MODE` | A sign-in asks Microsoft for | Use when |
|---|---|---|
| `preapproved` (default) | Whatever an administrator has already granted the app (`.default`) | An administrator grants consent once in Entra. Nobody sees a Microsoft consent prompt. |
| `incremental` | Only the Graph permissions of the features that person ticked | You want each token to be as narrow as the person's choice. People may see Microsoft's consent prompt, and permissions that need admin consent must still be granted first. |

In `preapproved` mode the features ticked at sign-in are enforced by the
Worker; the token itself carries everything granted to the app. In
`incremental` mode Microsoft enforces them as well.

## Security

| Control | How it works |
|---|---|
| Separate apps for users and admins | Tokens from the everyday app never carry directory, device or security permissions. A token for one endpoint is refused at the other, and each endpoint can only find and call its own tools. |
| Each person's own access | Every call uses the signed-in person's delegated Graph token. Microsoft 365 applies their mailbox, sharing and roles. There is no app-only access and no shared key. |
| Administrator check | By default the admin endpoint refuses, at sign-in, any account that holds no Entra administrator role. If the Worker cannot find out, it refuses. |
| Deny by default | Tools, categories and access classes are off until enabled, and a connection gets only what the person ticked. Both are checked on every call. |
| One tenant | Only accounts from `MS365_TENANT_ID` can sign in. The multi-tenant authorities (`common`, `organizations`) are refused as settings. |
| One request per tool | Arguments are validated against a closed schema. Every identifier is encoded as a single path segment, so an id such as `../users` cannot redirect a call. Paging cursors can only continue the request the tool built. |
| Deleting is soft | Mail goes to Deleted Items and files to the recycle bin; there is no permanent delete. Filing tools refuse to move mail into Deleted Items or Junk. |
| Careful sending | Outgoing HTML with scripts, event handlers, remote images or unsafe links is refused, not rewritten. Plain text is the default. |
| Guarded admin actions | Wipe, retire and device delete need the device's name as confirmation. The signed-in account cannot delete or block itself. Temporary passwords are generated by the server, must be changed at next sign-in, and are never logged. |
| Credentials stay in the Worker | App secrets are Cloudflare secrets. Each person's Microsoft tokens are stored encrypted with their sign-in, under a key only that client's own token unlocks. They are sent only to Microsoft, never follow a redirect, and are never given to an MCP client or written to a log. File downloads follow Graph's short-lived link without the token. |
| Sign-in | OAuth 2.1 with PKCE, from Cloudflare's [workers-oauth-provider](https://github.com/cloudflare/workers-oauth-provider), in front of Microsoft's own sign-in. The server's tokens are stored as hashes and last at most an hour. Sign-ins last 30 days. |
| Sign-in page | Shows the client's name and where access will be sent before anything goes to Microsoft. It cannot be framed. Its form, and Microsoft's answer, each work once, in the browser that started the sign-in. |
| Removing access | Disable the account or revoke its sessions in Entra: Microsoft refuses the next renewal and the sign-in ends, within the hour. An outage or an expired client secret makes renewals fail without signing anyone out. Pointing an endpoint at a different app registration signs its users out. |
| Audit trail | Each tool call writes one line to Workers Logs: endpoint, tool, user, client, access class, outcome and duration. Arguments, results and tokens are never logged. Microsoft's own audit logs record the calls as the user, through your app. |
| SharePoint allow-list | The `sites` tools reach only the sites in `SHAREPOINT_SITES`. Their SharePoint REST requests go to `/_api` under that site and nowhere else, with a token kept only in the Worker's memory and never followed through a redirect. |
| Fails closed | Until a missing secret or invalid `permissions.json` is fixed, the server answers nothing else. |

> [!IMPORTANT]
> The assistant reads text from Microsoft 365: mail, messages, documents,
> device names. That text may be written to mislead an AI, and anyone can send
> your users an email. This is the main reason reading is the only thing
> ticked by default, and the reason to think before ticking anything that
> includes high or critical [risk](#risk-ratings) tools.

<details>
<summary><strong>What the server does not protect against</strong></summary>

- **It relies on Microsoft 365's own access control.** What a person can
  reach is decided by Microsoft, from their account. `permissions.json`
  applies to everyone on an endpoint alike: it has no per-person rules beyond
  what each person ticks.
- **In `preapproved` mode, ticked features are enforced by the Worker, not by
  the token.** The Microsoft token behind a connection carries everything
  granted to its app. It never leaves the Worker, but a flaw in the Worker
  would not be contained by the token.
- **The administrator check runs at sign-in only.** An account that loses its
  role keeps its connection until the sign-in ends, although Microsoft then
  refuses what the role allowed. The check looks for *active* Entra roles: an
  administrator who is only eligible through Privileged Identity Management
  must activate a role before connecting, and one whose rights come only from
  Intune or Defender role-based access holds no Entra role and is refused. Set
  `ADMIN_REQUIRE_DIRECTORY_ROLE=false` for those cases and rely on
  **Assignment required**.
- **`graph_get` reads whatever the admin app's permissions allow.** It can
  only GET, but with `Directory.Read.All` and the rest that is most of the
  tenant's configuration. Set `"graph": "none"` to remove it.
- **A sign-in someone is talked into.** Anyone can ask your Worker to start a
  sign-in for an app of their own. A person who approves it and signs in gives
  that app their access. The sign-in page shows the app's name and where
  access will be sent, so read it before continuing.
- **An upload address is a credential in the assistant's hands.**
  `files_create_upload_session` returns an address that writes one file,
  without a token, until it expires. The server never logs it and tells the
  assistant to use it only for that upload, but it cannot stop an assistant
  that was talked into passing it on. The address can write that one file and
  nothing else, and it needs `files.write`, which starts unticked at sign-in.
- **Rate limiting is a brake.** Each sign-in step allows ten attempts a minute
  per visitor, counted per Cloudflare location.

</details>

## Settings

| Name | Kind | Default | Purpose |
|---|---|---|---|
| `MS365_TENANT_ID` | secret | required | Directory (tenant) ID, or a verified domain. Only its accounts can sign in. |
| `MS365_CLIENT_ID` | secret | required | Application (client) ID of the everyday app. |
| `MS365_CLIENT_SECRET` | secret | required | Its client secret (the Value). |
| `MS365_ADMIN_CLIENT_ID` | secret | none | Application (client) ID of the admin app. Without it there is no admin endpoint. Must differ from `MS365_CLIENT_ID`. |
| `MS365_ADMIN_CLIENT_SECRET` | secret | none | Its client secret. |
| `MS365_CONSENT_MODE` | variable | `preapproved` | `preapproved` or `incremental`. See [Consent modes](#consent-modes). |
| `ADMIN_REQUIRE_DIRECTORY_ROLE` | variable | `true` | `true` refuses admin sign-ins from accounts with no active Entra administrator role. |
| `READ_ONLY` | variable | `false` | `true` turns off every tool that is not `read`, on both endpoints. |
| `TOOL_MODE` | variable | `compact` | `compact` lists three tools per endpoint; `full` lists every available tool. |
| `MAX_RESPONSE_CHARS` | variable | `60000` | Longest response passed to the assistant. Longer lists are cut at an item boundary, with a note. |
| `SHAREPOINT_SITES` | secret | none | The SharePoint sites the `sites` tools may use, separated by commas. See [SharePoint sites](#sharepoint-sites). |

Variables in `wrangler.jsonc` are applied on every deploy. If you change one
in the Cloudflare dashboard, change it in `wrangler.jsonc` too, or the next
deploy changes it back. Client secrets expire: when one does, sign-ins and
renewals fail with a message naming the cause, and nobody is signed out. Create
a new secret in Entra and update the Worker.

## Development

```bash
npm install
```

```bash
npm test
```

```bash
npm run test:e2e
```

```bash
npm run typecheck
```

`npm test` runs the unit tests. `npm run test:e2e` starts the real Worker
locally and drives it with the official MCP client through the whole sign-in
for both endpoints, against a stand-in for Microsoft Entra and Graph.

To run the server yourself, copy `.dev.vars.example` to `.dev.vars`, fill it
in, and run:

```bash
npm run dev
```

Signing in to a local server needs `http://localhost:8787/callback` among the
app registrations' redirect URIs.

<details>
<summary><strong>Adding a tool</strong></summary>

Tools are plain objects in `src/catalog/`. Give the tool a name, one access
class, a closed argument schema with length limits, the Graph permissions it
needs and a `run` function that builds its request with the `` p`...` `` path
helper. Rate it in `src/catalog/risk.ts`, with a reason if it is high or
critical. Then:

```bash
npm run docs
```

```bash
npm test
```

`test/catalog.test.ts` checks the invariants every tool must meet. A tool in a
new category or access class is off until `permissions.json` allows it.

</details>

<details>
<summary><strong>Where things are</strong></summary>

| Path | What it is |
|---|---|
| `permissions.json` | The policy. |
| `src/catalog/` | The 171 tools, one file per area. |
| `src/catalog/risk.ts` | The risk rating of every tool. |
| `src/permissions.ts` | Reads and enforces the policy. |
| `src/graph.ts` | The Microsoft Graph client: paths, paging, downloads, response shaping. |
| `src/entra.ts` | Signs people in with Microsoft Entra and renews their tokens. |
| `src/auth.ts`, `src/pages.ts` | The sign-in flow, the administrator check and the pages people see. |
| `src/mcp.ts` | The MCP endpoints and the per-call checks. |
| `src/search.ts` | Tool search: keywords, word forms and typo correction. |
| `src/extract.ts`, `src/html.ts` | Text from Office files; HTML to text and the outgoing HTML check. |
| `src/index.ts` | Routing, and one OAuth server in front of both endpoints. |
| `test/e2e/` | The end-to-end run and the stand-in Microsoft. |

</details>

## Status and limits

- **Access classes, risk ratings and permission lists are a judgement call.**
  Check [docs/TOOLS.md](docs/TOOLS.md) for the tools you enable, and open an
  issue if a rating looks wrong. Where a
  `ReadWrite` permission is granted, the matching `Read` one is redundant and
  can be left out.
- **Gaps compared with Claude's Microsoft 365 connector**: no text extraction
  from PDFs (they are returned as files, up to 1 MB), no meeting transcripts
  or recordings, no images or web parts other than text on SharePoint pages,
  no OneDrive recycle bin, and dates must be ISO 8601
  rather than phrases such as "last week".
- **Size limits**: `files_upload`, `files_update_content` and
  `files_compose` write up to 4 MB. `files_create_upload_session` has no
  limit of its own, but only an assistant whose shell can reach your
  SharePoint host can use it. Downloads up to 10 MB, files returned as files
  up to 1 MB.
- **Some tools need extra licences**: sign-in logs and Conditional Access need
  Entra ID P1, risk tools need P2, advanced hunting needs Defender XDR, Intune
  tools need Intune. Microsoft's refusal is passed on with an explanation.
- **Named tools use Graph v1.0 only.** Some things administrators want exist
  only in Graph's beta API; `graph_get` can read beta when asked, and beta can
  change without notice.
- **`devices_set_enabled` and `devices_delete` need
  `Directory.AccessAsUser.All`**, which lets the admin app do anything in the
  directory the signed-in administrator can. They are off by default. Leave
  the permission off the app unless you enable them.
- **Search quality is measured on made-up phrases**, not real conversations.
- **Microsoft's own Graph MCP server was not studied.** Its documentation
  could not be reached while this was built, so nothing here is checked
  against it. The compact find, describe, call design follows this
  project's sibling, [ninjaone-mcp-worker](https://github.com/Winter/ninjaone-mcp-worker);
  the read-only-by-default admin policy follows
  [ms-365-admin-mcp-server](https://github.com/okapi-ca/ms-365-admin-mcp-server),
  which differs in using app-only access where this server uses each
  administrator's own.

## AI disclosure

This project was built quickly, with AI coding agents. AI wrote most of the
code, tests and documentation, including the tool catalogue, the access class
given to each tool and the Graph permission listed for it.

Treat it accordingly: read [Status and limits](#status-and-limits), check
[docs/TOOLS.md](docs/TOOLS.md) for every tool you enable, and start with the
read-only features before allowing anything that sends, changes or deletes.

## Project scope

microsoft-365-mcp-worker exposes Microsoft 365 to MCP clients as the person
using it, under a policy you control, from a Worker you own. Configuration
comes from `permissions.json` and Worker variables and secrets.

It intentionally does not include app-only (unattended) access, user accounts
or roles of its own (Microsoft Entra's are used), a way in for scripts that
cannot sign in through a browser, or a web UI for editing permissions.

## License

MIT. See [LICENSE](LICENSE).
