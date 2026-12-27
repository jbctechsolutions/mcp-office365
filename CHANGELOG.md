# Changelog

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.0.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

### Added

- **Agent skill in the Claude Code plugin** (`plugin/skills/office-365-assistant`):
  which tool to use, what the approval previews leave out, and which actions run
  in one step. A test checks its tool names against the registry.
- **Privacy page** at `docs/privacy.html`.

### Documentation

- Landing page brought up to date: 255 tools, the required app registration, the
  hosted option, and how to ask JBC to host it. The removed AppleScript backend
  is gone.
- README: corrected where sign-in tokens are stored.

## [5.1.1] - 2026-08-17

### Security

- **Production dependency tree is clear of known advisories (was 16).** Pins
  `@azure/msal-node` to 5.5.0, which drops its `uuid` dependency outright rather
  than patching around it — that transitive `uuid@^8.3.0` was the source of 7
  advisories on every install. The remaining 9 were in the remote connector's
  HTTP stack and resolved inside existing semver ranges (lockfile only, no
  manifest change): `@hono/node-server` (authorization bypass on protected
  static paths via encoded slashes, plus middleware bypass via repeated
  slashes), `hono` (cookie attribute injection via unsanitized `setCookie`
  domain/path; timing-comparison hardening), `express-rate-limit`
  (IPv4-mapped IPv6 addresses bypassing per-client limits), `path-to-regexp`
  and `ajv` (ReDoS), `ip-address`, `fast-uri`, `qs`, and `body-parser`.

  The `@hono/node-server` and `express-rate-limit` advisories are the load
  bearing ones for the deployed connector: it is an authenticated multi-user
  HTTP surface, so an authorization bypass and a rate-limit bypass are
  reachable in the shape the connector is actually deployed in.

  Dev-only tooling still carries advisories that need semver-major bumps; those
  do not ship in the published package and are tracked separately.

## [5.1.0] - 2026-08-14

### Added

- **Teams messaging on the remote connector's pinned tool surface.** Team,
  channel, and chat discovery; message reads; channel posts and replies; chat
  sends; and reactions — taking the pinned surface from 142 to 161 tools. No new
  server code: every tool already existed and is declared for the Graph backend,
  so this widens an allow-list rather than adding behaviour. Local stdio and
  `fullAccess` users are unaffected; they already had these tools.

  Requires the matching delegated Graph scopes on the connector's API app
  (`Team.ReadBasic.All`, `Channel.ReadBasic.All`, `ChannelMessage.Read.All`,
  `ChannelMessage.Send`, `Chat.Read`, `ChatMessage.Send`) and tenant admin
  consent. `Chat.Read` + `ChatMessage.Send` is deliberately narrower than the
  single `Chat.ReadWrite` that would also cover them.

### Changed

- **Deliberate exclusions from the pinned surface, each pinned out by test.**
  Teams channel lifecycle (`create_channel`, `update_channel`,
  `prepare`/`confirm_delete_channel`) stays out as org-structure change rather
  than messaging — the same blast-radius reasoning that keeps `delete_plan` out.
  `list_team_members` stays out because it is the only Teams tool requiring
  `TeamMember.Read.All`, and a directory-read scope for one convenience tool is a
  poor least-privilege trade.

### Fixed

- **`find_chat` removed from the pinned surface — a read-named write.** Given a
  single email or UPN, `findChatsAsync` calls `createChat` unconditionally, so a
  "find" could open a 1:1 chat thread with someone: a write, with no
  `prepare_`/`confirm_` pair to approve it, on a tool registered
  `destructive: false`. Use `list_chats` / `get_chat` to locate an existing
  conversation. A new contract test guards the class — no tool named
  `list_`/`get_`/`find_`/`search_`/`check_` may be non-read-only. Local stdio is
  unaffected.

### Documentation

- **The remote connector's first pilot is closed.** Throttling was never measured
  during it, so watch for that as you add users.
- **Provisioning moves to a security group.** `docs/remote/provisioning.md` Step 2
  is now "add them to the access group" instead of a per-user portal assignment,
  with the group's app assignment codified in Terraform and its membership
  deliberately left out of Terraform state. Offboarding states both required
  steps: group removal **and** `revoke`.
- **Consent-before-deploy is recorded as the preferred ordering.** A revision
  created after admin consent starts with an empty MSAL OBO cache, so the deploy
  is the cache clear and there is no ~90-minute stale-token window.
- **User guide** gains a Teams section and corrects setup steps that still
  described adding a custom connector by URL.

## [5.0.2] - 2026-08-11

### Fixed

- **A fatal startup error is no longer truncated on a piped stderr.** The error
  path did `console.error` then `process.exit(1)`, which can terminate before an
  asynchronous stderr drains — on the output that explains why the server died.
  Same fix already applied to the Node-floor guard in 5.0.1: set
  `process.exitCode` and let the process end.

### Documentation

- Recorded a measured correction on the runtime floor: `node:sqlite`
  is warning-free only from Node **24.15+**, not from 24.0 as 5.0.0's rationale
  assumed. `engines.node` deliberately stays `>=24.0.0` — Node 24.0–24.14 works
  and merely emits an `ExperimentalWarning`, and narrowing supported versions in
  a patch is not worth cosmetic stderr noise.

## [5.0.1] - 2026-08-11

### Fixed

- **An unsupported Node.js now fails with an actionable message instead of a raw
  module-resolution stack** (#76). npm only warns on an unsatisfied `engines`,
  so v5.0.0 installs fine on Node 20/22 and then died at launch with
  `ERR_UNKNOWN_BUILTIN_MODULE` — which an MCP host shows as an unexplained
  "failed to connect". The entry point now checks the runtime first and names
  the remedies, including pinning `@4` for Node 20+ support. The check lives in
  a standalone entry module because ESM resolves the whole graph before running
  any of it, so a check inside the server could never fire.

## [5.0.0] - 2026-08-11

### Changed

- **BREAKING: Node.js 24 or newer is now required** (#108). `engines.node` moves
  from `>=20.0.0` to `>=24.0.0`, and the CI matrix drops to 24.x/26.x. Note that
  npm only *warns* on an unsatisfied `engines` by default — it rejects the
  install only under `engine-strict=true` — so a Node 20 or 22 user can install
  this version and then fail at startup. Node 20 is EOL (April 2026); Node 22
  users should stay on 4.5.x.
- **The durable state store runs on `node:sqlite` instead of `better-sqlite3`**
  (#108). This is the reason for the Node floor, and it removes the last
  compiled dependency: no native binding remains to mismatch, so the ABI
  failures behind #88, #95, and the 2026-08-10 recurrence are now structurally
  impossible rather than diagnosed (#77, #99) or auto-healed (#107). Existing
  `state.db` files are read in place — SQLite's file format is
  driver-independent, verified cross-driver against a real 2,083-alias store.
  Behavior is preserved deliberately: `BEGIN IMMEDIATE` on alias registration,
  an idempotent `close()`, and foreign-key enforcement pinned off (`node:sqlite`
  defaults it on, better-sqlite3 did not).
- The container builds and runs on Node 24 rather than Node 26 (#109), matching
  the toolchain pin #99 established. The toolchain guard now covers the
  Dockerfile — its absence is how the Node 26 pin survived that repin — and
  asserts every stage shares one Node major.

### Removed

- `better-sqlite3` and `@types/better-sqlite3` (#108). No production dependency
  ships a native artifact anymore.
- The unreachable legacy SQLite data layer — `src/database/connection.ts`,
  `queries.ts`, `index.ts`, and the `OutlookRepository` runtime half. Dead since
  the AppleScript backend was removed, constructed by nothing.
  `src/database/repository.ts` remains as the shared row/repository *types*.
- `scripts/ensure-native.mjs` and its `pretest` / `prestart:dev` hooks. Added in
  #107 to auto-rebuild an unloadable binding, then superseded before ever
  shipping in a release — with no binding, there is nothing to heal.

## [4.5.1] - 2026-08-10

### Fixed

- **`reply_as_draft` and `forward_as_draft` no longer drop the quoted thread.**
  Both passed their comment as `message.body` on `createReply`/`createReplyAll`
  (or PATCHed `body` after `createForward`). Graph applies `message` as a
  property overwrite on the draft it just generated, so that replaced the
  generated body — quote, `<hr>`, and all — with the comment alone. Verified
  against live Graph: a reply draft went from 65,313 B to 131 B. Because
  `include_signature` defaults to `true`, the comment was never null and the
  thread was lost on *every* call, not just ones with comment text. Both now
  route the body through Graph's `comment` parameter, which inserts it above
  the quote; `forward_as_draft` PATCHes only `toRecipients`.
- **`update_draft` keeps the `<hr>` above the quoted thread.** The marker regex
  sliced from `<div id="divRplyFwdMsg">`, dropping the separator Graph places
  immediately before it on every edit.
- **Plain-text reply/forward bodies are HTML-escaped.** A quoted draft is always
  an HTML body, so `body_type: 'text'` content is `<pre>`-wrapped — previously
  unescaped, which rendered markup the sender typed literally.

## [4.5.0] - 2026-08-06

### Added

- **Full Planner support** (#102) — 255 tools (Planner 28), closing the
  2026-08-06 Planner audit gaps:
  - Labels: `applied_categories` (category1..category25) on task create/update
    and all task reads; label names via new `get_plan_details` /
    `update_plan_details`
  - Plan sharing: new `update_plan_sharing` (sharedWith GUIDs; destructive,
    excluded from the remote default surface)
  - Plan deletion: two-phase `prepare_delete_plan` / `confirm_delete_plan`
    (cascades to buckets and tasks)
  - Ordering: writable `order_hint` on bucket/task create+update; current hints
    now returned by both task list reads
  - Creation ergonomics: `percent_complete`, `description`, `checklist` at
    `create_planner_task` with an explicit `details_warning` recovery contract
    (auth failures rethrow)

### Fixed

- `update_planner_task_details` description no longer claims a manual ETag
  prerequisite; README ETag section now describes the actual
  fetch-fresh-before-write behavior

## [4.4.0] - 2026-07-25

### Added

- **Resolve/send Teams chat by participant** (#97) — eliminates the N+1
  `list_chats` → `list_chat_members` walk before sending:
  - `prepare_send_chat_message` accepts optional `to` (emails/UPNs) as an
    alternative to `chat_id`; 1:1 uses Graph get-or-create (`POST /chats`)
  - new `find_chat` tool matches by email/UPN (exact) or display name
    (case-insensitive; returns all candidates when ambiguous)
  - `list_chats` gains `expand_members` to inline member identities in one call
- **`--state-dir <path>` flag** (#99) to set the durable state-store directory,
  resolving `--state-dir` > `OUTLOOK_MCP_STATE_DIR` > default `~/.mcp-office365`.
  It is now honored at every store-open path (stdio, `serve`, `revoke`, `audit`) —
  the default stdio launch previously ignored even the env var. A `start:dev`
  script launches against an isolated `~/.mcp-office365-dev` so a dev build can't
  migrate an installed build's `state.db`.

### Changed

- **Pinned the toolchain to Node 24 LTS** (#99), reversing the Node-26 pin from
  #88 for the dev/release/integration legs. Publishing/building under a non-LTS
  (Current) Node ships a native ABI that LTS consumers can't load; the CI test
  matrix still exercises 20/22/24/26.

### Fixed

- **Clearer state-store failure messages** (#99): a native-load (ABI) failure now
  names the offending binding path alongside the remediation, and a forward-schema
  open (a `state.db` migrated by a newer build) degrades with an actionable message
  pointing at `--state-dir` isolation instead of a bare "unavailable" warning.

## [4.3.0] - 2026-07-13

### Added

- **Planner task chat messages** (#86) — five tools on the `planner` preset for the Comments tab:
  `list_planner_task_messages`, `create_planner_task_message`, `update_planner_task_message`,
  `prepare_delete_planner_task_message`, and `confirm_delete_planner_task_message`. Uses Microsoft
  Graph **beta** (`/planner/tasks/{id}/messages`); delegated permissions only (`Tasks.Read` to list,
  `Tasks.ReadWrite` to write). Comments mint durable `pm_` tokens (composite task + message id).
  `mention_user_ids` accepts Entra user ids or emails and builds Skype mention HTML automatically.

## [4.2.1] - 2026-07-11

### Fixed

- **Actionable startup error when the better-sqlite3 native module cannot load** (#77). A Node ABI
  mismatch (e.g. the npx cache compiled under a different Node.js than the one running) or a missing
  compiled binding used to crash the server with a raw `dlopen` stack — the in-memory state-store
  fallback is backed by the same native module, so it just rethrew. The server now fails fast with
  the running Node.js version and the exact fix commands (`npm rebuild better-sqlite3`, clear the
  npx cache, or run under the matching Node.js). A no-sqlite graceful degrade is tracked in #76.
- **`serverInfo.version` now reports the version the build was made from** (#77). It previously read
  `package.json` at runtime, so a stale `dist/` (e.g. an `npm link` dev setup) misreported the
  current release version while running old code. `npm run build` now stamps `dist/build-info.json`
  and the server reports that; `package.json` remains the fallback when running from source.
- **Checked-in `.mcp.json` server entries work under 4.2.0+** (#77). The repo and plugin MCP configs
  now pass `OUTLOOK_MCP_CLIENT_ID` / `OUTLOOK_MCP_TENANT_ID` through from the environment (required
  since #75).

## [4.2.0] - 2026-07-11

### Changed

- **Authentication now requires your own Azure AD app registration** (#75). The previously embedded
  default client ID no longer exists, and a single embedded app cannot complete device-code sign-in
  for arbitrary tenants anyway. `OUTLOOK_MCP_CLIENT_ID` is now required — the server fails fast with
  setup guidance if it is unset. Set `OUTLOOK_MCP_TENANT_ID` as well for a single-tenant app (it
  still defaults to `common`). Deployments already overriding these env vars are unaffected.

### Fixed

- **Clear error instead of `undefined` + `invalid_grant` on a bad auth config** (#75). A 400 from the
  Microsoft `/devicecode` endpoint (e.g. `AADSTS50059` for a single-tenant app requested via `common`,
  or `AADSTS700016` for an app missing from the tenant) is swallowed by msal-node into an empty
  device-code response. Sign-in now detects this and reports the real tenant/app mismatch instead of
  printing `undefined` for the code and dying with a misleading `invalid_grant`.
- **Unknown tool names no longer trigger a sign-in** (#75). Calling a tool that is not registered now
  returns a validation error before the Graph backend initializes, so a typo can no longer kick off a
  device-code prompt.

## [4.1.0] - 2026-07-10

### Added

- **SharePoint document-library write support** (#71). New tools for filing documents into a team
  SharePoint site's document library: `create_library_folder` (create a folder in a library or
  subfolder) and the confirm-gated `prepare_upload_library_file` / `confirm_upload_library_file`
  (upload a local file). Both honor `conflict_behavior` (no silent overwrites by default) and mint
  durable `li_` tokens for the new items, so results flow straight into `list_library_items` /
  `download_library_file`. Simple upload is limited to 4 MB.

### Fixed

- **Sending mail now works** (#72). `Mail.Send` was missing from the requested Graph scopes, so
  `Mail.ReadWrite` alone left every send path failing with `GRAPH_PERMISSION_DENIED`. Added
  `Mail.Send`; corrected the README permissions table (which wrongly claimed `Mail.ReadWrite` could
  send).

### Changed

- SharePoint scope upgraded from `Sites.Read.All` to `Sites.ReadWrite.All` to support the new
  document-library write tools (#71).
- **Re-consent required.** Both scope changes are delegated, so existing users must re-authenticate
  (`npx @jbctechsolutions/mcp-office365 auth --force`) for the refreshed token to carry `Mail.Send`
  and `Sites.ReadWrite.All`. Custom `OUTLOOK_MCP_CLIENT_ID` app registrations must also add these
  delegated permissions in Azure AD.

## [4.0.1] - 2026-07-09

### Fixed

- **Install failure on Node.js 26.** The `better-sqlite3` dependency was pinned to `12.6.2`, whose
  `engines.node` caps at `25.x`. On Node 26 (`npx -y @jbctechsolutions/mcp-office365`), the install
  aborts with `EBADENGINE`/`notsup` and the server never starts. Bumped `better-sqlite3` to
  `^12.11.1` (adds `26.x` support). No API or behavior changes — patch release, no re-consent needed.

## [4.0.0] - 2026-07-09

The v4.0.0 release completes the **durable-ID rollout** and the **Graph-only** transition, and adds
several coverage tools. It is a **major** release: the ID format returned to clients changed (numeric
hash → opaque token) and the AppleScript backend was removed. Read the **Migration guide** at the
bottom before upgrading — most integrations need small changes to how they handle IDs.

### ⚠️ Breaking changes

#### 1. Entity IDs are now opaque durable tokens, not numeric hashes

Every entity ID the server returns is now an opaque, prefixed **durable token** (e.g.
`em_QQ...`, `td_a1b2...`) instead of the old v2 numeric hash. Tokens are stable across sessions and,
for self-encoding kinds, across machines. Tools accept a token wherever they previously took a numeric
ID; passing a **legacy numeric ID now fails** with `NUMERIC_ID_UNSUPPORTED`.

There are two token shapes:

- **Self-encoding** — the token carries the immutable Graph ID directly (base64url), so it resolves by
  decode with no server-side state and survives a lost/cold state store or a different machine.
- **Alias-backed** — the token is a short deterministic digest backed by the machine-local alias table
  (SQLite `state.db`). These are account-scoped; on a cold/foreign store they return `ID_UNKNOWN` and
  must be refreshed by re-listing the parent collection.

**Prefix reference (by family):**

| Family | Prefixes | Kind |
|--------|----------|------|
| Mail message | `em_` | self-encoding |
| Calendar event | `ev_` | self-encoding |
| Contact | `ct_` | self-encoding |
| Mail/calendar folder | `fd_` | self-encoding |
| OneDrive drive item | `dr_` | self-encoding |
| OneNote notebook / section / page | `nb_` / `ns_` / `np_` | self-encoding |
| Team | `tm_` | alias-backed |
| Channel | `cn_` | alias-backed |
| Channel message | `xm_` | alias-backed |
| Chat | `ch_` | alias-backed |
| Chat message | `cm_` | alias-backed |
| Task | `td_` | alias-backed |
| Task list | `tl_` | alias-backed |
| Task sub-resources (checklist item / linked resource / task attachment) | `ci_` / `lr_` / `ta_` | alias-backed |
| Mail attachment | `at_` | alias-backed |
| Mail rule | `mr_` | alias-backed |
| Contact folder | `cf_` | alias-backed |
| Category | `cg_` | alias-backed |
| Focused-inbox override | `fo_` | alias-backed |
| Calendar permission | `cp_` | alias-backed |
| Online meeting | `om_` | alias-backed |
| Meeting recording / transcript | `rc_` / `tr_` | alias-backed |
| SharePoint site / document library / library item | `si_` / `dl_` / `li_` | alias-backed |
| Planner plan / bucket / task | `pl_` / `pb_` / `pt_` | alias-backed |
| SharePoint list / list item | `sl_` / `sn_` | alias-backed |

**New typed error codes** an agent/client may now encounter (all non-retriable; each carries a
`suggestion` telling the caller to re-list):

- `NUMERIC_ID_UNSUPPORTED` — a legacy v2 numeric hash ID was passed on the Graph backend.
- `ID_ENTITY_MISMATCH` — a token for one entity kind was passed where another kind was expected
  (e.g. a folder token to a message tool).
- `ID_UNKNOWN` — an alias-backed token could not be resolved (unknown, or a cold/lost state store).
- `ID_FOREIGN_ACCOUNT` — the token was minted under a different signed-in account.
- _(also defined, rarer: `ID_STALE`, `ID_COLLISION`.)_

#### 2. AppleScript backend removed (Graph-only server)

The AppleScript backend was removed (already on `main`). The server now talks only to Microsoft Graph.

- Removed the `USE_APPLESCRIPT` environment variable (it is now ignored — the server always serves the
  Graph surface).
- Removed the Apple-only tools `list_notes`, `get_note`, `search_notes` (superseded by the OneNote
  tools — see Added), and `list_accounts` (no Graph analog).

#### 3. New Graph scopes require re-consent

New tools call Graph endpoints that need additional delegated scopes. **Existing installs must
re-consent** (the app will prompt on first use, or an admin can pre-grant):

- `Notes.ReadWrite` — OneNote tools.
- `Mail.Read.Shared`, `Calendars.Read.Shared`, `Files.Read.All` — shared-mailbox / delegate-access tools.

#### 4. Pending v3 approval tokens are upgraded on read

`ApprovalToken.targetId` is now a `string` (was `string | number`). A two-phase approval token minted
by **v3** and still pending in `state.db` at upgrade time may have persisted a numeric target sentinel
(e.g. `0` for `send_email` / `upload_file`); it is coerced to a string when read, so those in-flight
tokens stay confirmable across the upgrade. No action needed.

### Added

- **OneNote tools** (Graph `/me/onenote`, durable `nb_`/`ns_`/`np_` tokens): `list_notebooks`,
  `list_note_sections`, `list_note_pages`, `get_note_page`, `search_note_pages`, `create_note_page`.
  These replace the removed Apple Notes tools.
- **`list_my_planner_tasks`** — the current user's Planner tasks across all plans (`GET /me/planner/tasks`).
- **SharePoint Lists tools** (durable `sl_`/`sn_` tokens): `list_lists`, `get_list`, `create_list`,
  `list_list_columns`, `list_list_items`, `get_list_item`, `create_list_item`, `update_list_item`, and a
  two-phase `prepare_delete_list_item` / `confirm_delete_list_item`.
- **Shared-mailbox / delegate access** (read-only; `/users/{upn}/…`): `list_shared_mailbox_folders`,
  `list_shared_mailbox_emails`, `get_shared_mailbox_email`, `search_shared_mailbox_emails`,
  `list_shared_calendar_events`, `get_shared_calendar_event`, `list_shared_user_drive_items`,
  `search_shared_user_drive_items`.
- **Delta-sync change tracking**: `what_changed` (report what changed since the last sync using a
  local mirror) and `reset_change_tracking`.

Total tool count: **241**.

### Changed

- **Planner writes are now fetch-before-update.** The Planner ETag is mutable and per-sub-resource, so
  it is no longer cached inside the ID; each write fetches a fresh `@odata.etag`, PATCHes with
  `If-Match`, and retries once on a `412`. Semantics are **last-writer-wins** across a stateless
  get→update — a lone editor no longer sees spurious `412 Precondition Failed` errors.

### Removed

See **Breaking changes #2** — the AppleScript backend, the `USE_APPLESCRIPT` env var, and the
`list_notes` / `get_note` / `search_notes` / `list_accounts` tools.

### Durable IDs, canonical schemas & confirmation (U5b / U6 / U11 / U5b-3)

- **All entity IDs are now durable tokens (completes U5b).** The migration begun in v3 is finished:
  every Graph entity — mail, calendar, contacts, folders, drive items, OneNote, tasks/task-lists and
  their checklist/linked-resource/attachment sub-resources, mail attachments/rules/categories/
  focused-overrides, contact folders, teams/channels/chats and their messages, calendar permissions,
  online meetings/recordings/transcripts, SharePoint sites/libraries/items and Lists, and Planner
  plans/buckets/tasks — returns and accepts a durable token (see the prefix table). The legacy
  in-session numeric-hash cache and the `hashStringToNumber` function are gone; all id types are now
  plain `string`.
- **U6 — canonical ID schemas + next-action hints.** Every tool's ID parameter references one canonical
  per-entity Zod schema (`.trim()`-normalized, prefix-named description), so validation and tool docs
  are consistent across the whole surface; ID classification stays authoritative in the resolver
  (a numeric string now fails with `NUMERIC_ID_UNSUPPORTED` at that single point). `list_*` / `search_*`
  / `create_*` results carry a short `next` hint naming the natural follow-up tool for the IDs returned.
- **U11 — inline confirmation (`--confirm elicit`).** New server flag `--confirm token|elicit`
  (default `token` = the existing two-phase flow). In `elicit` mode a destructive `prepare_*` asks the
  user inline via MCP elicitation (capability-gated, ~60s) and, on accept, runs the paired `confirm_*`
  in one round-trip; **decline** invalidates the token; **cancel / timeout / no elicitation capability**
  gracefully **degrade** to returning the durable approval token. Fail-closed — nothing executes without
  an explicit accept.
- **U5b-3 — move-durable Exchange IDs.** Mail/event/contact requests now send
  `Prefer: IdType="ImmutableId"` (scoped to Outlook item endpoints under `/me` or `/users/{id}`;
  Teams/chat/To-Do excluded), so `em_`/`ev_`/`ct_` tokens survive an item moving between folders.
  `$search`-minted IDs (which Graph returns in default form even with the header) are upgraded to
  immutable at mint via `translateExchangeIds`. Verified against live Graph that the header only shapes
  the *response* ID format — either ID form resolves in a request URL — so no previously-issued token
  breaks. (A `translate-on-resolve` fallback and a `degraded_ids` count are deferred to a later release.)

### Migration guide

1. **Treat every ID as opaque.** Do not parse, construct, or infer meaning from an ID's characters. Pass
   back exactly the token the server returned.
2. **Always re-list to obtain current IDs.** Get IDs from the relevant `list_*` / `search_*` / `get_*`
   response, then use them immediately in the same or a follow-up call. Do **not** persist old v2 numeric
   IDs — they now return `NUMERIC_ID_UNSUPPORTED`.
3. **Handle a cold alias store.** Alias-backed tokens (see the table) are account- and machine-scoped and
   live in the local `state.db`. After a machine change, a wiped store, or signing in as a different
   account, a previously-issued alias token returns `ID_UNKNOWN` / `ID_FOREIGN_ACCOUNT` — recover by
   re-listing the parent collection to re-mint a fresh token. Self-encoding tokens (`em_ ev_ ct_ fd_ dr_
   nb_ ns_ np_`) are not affected.
4. **Re-consent the new Graph scopes** (`Notes.ReadWrite`; `Mail.Read.Shared`, `Calendars.Read.Shared`,
   `Files.Read.All`) before using the OneNote and shared-mailbox tools.
5. **Drop any dependence on the AppleScript backend / `USE_APPLESCRIPT`.** Replace `list_notes` /
   `get_note` / `search_notes` usage with the OneNote tools; there is no replacement for `list_accounts`.

## [3.0.0] - 2026-07-08

Version 3.0.0 is a major release centered on **reliability, a typed error
contract, structured search, durable state, and an MCP-native surface**. The
codebase moved to a single **tool registry** (the 6747-line dispatch monolith is
gone; `src/index.ts` is now a thin entrypoint). The AppleScript backend is
**frozen and deprecated** (still functional, no new v3 features; removal targeted
for v4). Notes tools continue to work.

### ⚠️ Breaking changes — migration matrix

| Area | v2 | v3 | What to change |
| --- | --- | --- | --- |
| **Tool errors** | plain text `GRAPH_ERROR: <message>` / `DATABASE_ERROR: <message>` | JSON envelope `{ "code", "message", "retriable", "suggestion" }` on `isError` results | Parse the JSON envelope; branch on the stable `code` (e.g. `AUTH_EXPIRED`, `THROTTLED`, `GRAPH_UNAVAILABLE`, `VALIDATION_ERROR`, `NOT_FOUND`, `READ_ONLY_MODE`) instead of string-prefix matching. |
| **`search_emails_advanced`** | raw KQL `query: string` (+ `folder_id`) | structured criteria: `from`, `to`, `subject_contains`, `body_contains`, `text`, `received_after`, `received_before`, `has_attachments`, `is_unread`, `importance` | Replace the KQL string with structured params — no KQL to get wrong. `folder_id` removed (search is mailbox-wide; folder scoping returns in a later release). |
| **Auth failure** | opaque `DATABASE_ERROR: post_request_failed: invalid_grant`, or a hung device-code prompt | typed `AUTH_EXPIRED` envelope with a `Run: npx @jbctechsolutions/mcp-office365 auth` hint | Re-authenticate via the CLI when you see `AUTH_EXPIRED`. First-time device-code auth is unchanged. |
| **`--read-only`** | excluded only destructive tools | excludes **all** non-read tools (only `readOnlyHint: true` exposed); calling a write returns `READ_ONLY_MODE` | Non-destructive writes (e.g. `create_draft`, `mark_email_read`) are no longer available under `--read-only`. |
| **Server version** | hardcoded | read from `package.json` | None (informational). |

### Added
- **Resilient Graph transport** — a middleware chain with jittered retry/backoff on `429` + `502/503/504` honoring `Retry-After`, restricted to idempotent reads (never `sendMail`/writes). Binary downloads (`download_file`, `download_library_file`, meeting recordings, photos) fixed to return bytes; `list_online_meetings` `$top` rejection fixed.
- **Typed error envelope** — every failure returns `{ code, message, retriable, suggestion }` from a single mapping point, with a stable code vocabulary.
- **`--preset <names>` and `--read-only` CLI flags** — scope the exposed tool surface (`mail`, `calendar`, `contacts`, `tasks`, `notes`, `teams`, `planner`, `files`, `sharepoint`, `excel`, `people`, `meetings`, or `all`). Every tool now carries MCP annotations.
- **Durable state store** — SQLite at `~/.mcp-office365/state.db` (WAL, `0700`/`0600` at-rest permissions, account-stamped) backing durable IDs and approvals; degrades to in-memory if unavailable.
- **Durable two-phase approvals** — approval tokens persist across restarts and windows with a 24h TTL and atomic, idempotent redemption.
- **Structured email search** — compiled server-side to `$filter` / quoted `$search` / `POST /search/query`, eliminating the #1 KQL-rejection failure class.
- **Auth resilience** — an expired/revoked session surfaces `AUTH_EXPIRED` (with a re-auth hint) instead of an opaque error or an unwatchable device-code hang.
- **Durable-ID library** — self-encoding + alias-backed typed tokens with a universal resolver (the foundation; becoming the default ID scheme in a later release).

### Changed
- Registry-driven architecture: a single `ToolDefinition` source of truth; `src/index.ts` reduced from 6747 to ~440 lines. AppleScript backend frozen + deprecated.

### Deferred to a later release
- Making durable IDs the default ID scheme (replacing the numeric hash IDs) across all tools.
- Canonical per-entity schemas with alias coercion + next-action hints.
- Elicitation confirm mode (`--confirm elicit`).
- Delta-sync local mirror + `what_changed`.

## [v2.5.0] - 2026-03-09

### Added
- **Comprehensive README rewrite** with full tool reference for all tools across 27 categories
- **4 Planner Visualization tools** with 4 output formats (HTML, SVG, Markdown, Mermaid):
  - `generate_kanban_board` — Kanban view of tasks grouped by bucket with priority colors
  - `generate_gantt_chart` — Gantt timeline with start/due dates
  - `generate_plan_summary` — Overview stats, assignee workload, overdue items
  - `generate_burndown_chart` — Burndown/burnup of completed vs remaining tasks
- **6 Meeting Recordings & Transcripts tools** (Teams):
  - `list_online_meetings` / `get_online_meeting` — browse Teams meetings
  - `list_meeting_recordings` / `download_meeting_recording` — access recordings
  - `list_meeting_transcripts` / `get_meeting_transcript_content` — access transcripts (VTT/text)
- **4 Message Reaction tools** (Teams):
  - `list_message_reactions` — list reactions on channel/chat messages
  - `prepare_add_message_reaction` / `confirm_add_message_reaction` — two-phase reaction add
  - `remove_message_reaction` — remove own reaction
- **11 OneDrive tools**:
  - `list_drive_items` / `search_drive_items` / `get_drive_item` — browse and search files
  - `download_file` — download to local filesystem
  - `prepare_upload_file` / `confirm_upload_file` — two-phase upload
  - `list_recent_files` / `list_shared_with_me` — quick access to recent and shared files
  - `create_sharing_link` — create view/edit sharing links
  - `prepare_delete_drive_item` / `confirm_delete_drive_item` — two-phase delete
- **6 SharePoint tools**:
  - `list_sites` / `search_sites` / `get_site` — browse SharePoint sites
  - `list_document_libraries` / `list_library_items` — navigate document libraries
  - `download_library_file` — download SharePoint files
- **6 Excel Online tools**:
  - `list_worksheets` / `get_worksheet_range` / `get_used_range` — read spreadsheet data
  - `prepare_update_range` / `confirm_update_range` — two-phase cell updates
  - `get_table_data` — read named table rows
- **Graph $batch infrastructure** for future performance optimization

### Changed
- GitHub repository renamed from `mcp-outlook-mac` to `mcp-office365`

## [v2.4.0] - 2026-03-07

### Added
- **17 Microsoft Planner tools** (Phase 5) bringing the total to ~189 tools
- **Plans** (4 tools):
  - `list_plans` / `get_plan` — browse planner plans
  - `create_plan` / `update_plan` — create and modify plans (with ETag concurrency)
- **Buckets** (5 tools):
  - `list_buckets` / `create_bucket` / `update_bucket` — manage plan buckets
  - `prepare_delete_bucket` / `confirm_delete_bucket` — two-phase bucket deletion
- **Planner Tasks** (6 tools):
  - `list_planner_tasks` / `get_planner_task` — browse tasks with assignments, priority, dates
  - `create_planner_task` / `update_planner_task` — create/update with bucket, assignments, priority
  - `prepare_delete_planner_task` / `confirm_delete_planner_task` — two-phase task deletion
- **Task Details** (2 tools):
  - `get_planner_task_details` / `update_planner_task_details` — rich description, checklist, and references
- **ETag caching** for all Planner write operations (plans, buckets, tasks, task details) with automatic `If-Match` header management

## [v2.3.0] - 2026-03-07

### Added
- **8 People API tools** (Phase 4) bringing the total to ~172 tools
- `list_relevant_people` — AI-ranked relevant contacts based on communication patterns
- `search_people` — search people by name or email
- `get_manager` / `get_direct_reports` — organizational chart navigation
- `get_user_profile` — detailed user profile by email or ID
- `get_user_photo` — download user profile photo to disk
- `get_user_presence` / `get_users_presence` — real-time presence status (single and batch)

## [v2.2.0] - 2026-03-07

### Added
- **13 Microsoft To Do extended tools + 2 extended** (Phase 3) bringing the total to ~164 tools
- **Checklist Items** (5 tools):
  - `list_checklist_items` / `create_checklist_item` / `update_checklist_item` — manage subtasks on To Do tasks
  - `prepare_delete_checklist_item` / `confirm_delete_checklist_item` — two-phase deletion
- **Linked Resources** (4 tools):
  - `list_linked_resources` / `create_linked_resource` — attach web links to tasks
  - `prepare_delete_linked_resource` / `confirm_delete_linked_resource` — two-phase deletion
- **Task Attachments** (4 tools):
  - `list_task_attachments` / `create_task_attachment` — attach files to tasks (base64)
  - `prepare_delete_task_attachment` / `confirm_delete_task_attachment` — two-phase deletion
- **Categories on Tasks**: `create_task` and `update_task` now accept optional `categories: string[]` parameter

## [v2.1.0] - 2026-03-07

### Added
- **20 Microsoft Teams tools** (Phase 2) bringing the total to ~151 tools
- **Teams & Channels** (8 tools):
  - `list_teams` — list all joined teams
  - `list_channels` / `get_channel` — browse and inspect channels
  - `create_channel` / `update_channel` — create and modify channels
  - `prepare_delete_channel` / `confirm_delete_channel` — two-phase channel deletion
  - `list_team_members` — list team membership with roles
- **Channel Messages** (6 tools):
  - `list_channel_messages` — list recent messages in a channel (with pagination)
  - `get_channel_message` — get a message with all its replies
  - `prepare_send_channel_message` / `confirm_send_channel_message` — two-phase message sending
  - `prepare_reply_channel_message` / `confirm_reply_channel_message` — two-phase reply sending
- **Chats** (6 tools):
  - `list_chats` — list recent 1:1, group, and meeting chats
  - `get_chat` — get chat details with web URL
  - `list_chat_messages` — list recent messages in a chat
  - `prepare_send_chat_message` / `confirm_send_chat_message` — two-phase chat message sending
  - `list_chat_members` — list chat participants with roles

## [v2.0.0] - 2026-03-07

### Breaking Changes
- **Package renamed** from `@jbctechsolutions/mcp-outlook-mac` to `@jbctechsolutions/mcp-office365`
- **Binary renamed** from `mcp-outlook-mac` to `mcp-office365`
- **OAuth scopes expanded** to include Teams, People, Planner, and Presence permissions (users will need to re-consent)

### Added
- **115 tools** (up from 74) across mail, calendar, contacts, tasks, and new M365 domains
- **13 new feature tools** (v1.5.0 -> v1.6.0 equivalent):
  - `set_email_importance` -- set email priority (low/normal/high)
  - `add_draft_attachment` / `add_draft_inline_image` -- add attachments to existing drafts
  - `get_emails` -- batch fetch up to 25 emails by ID
  - `list_conversation` -- thread/conversation view
  - `search_emails_advanced` -- KQL search with from:, subject:, hasAttachments:, date ranges
  - `check_new_emails` -- delta sync for incremental email polling
  - `list_mail_rules` / `create_mail_rule` / `prepare_delete_mail_rule` / `confirm_delete_mail_rule` -- inbox rule management
  - `list_task_lists` / `rename_task_list` / `prepare_delete_task_list` / `confirm_delete_task_list` -- task list management
  - `list_contact_folders` / `create_contact_folder` / `prepare_delete_contact_folder` / `confirm_delete_contact_folder` -- contact folder management
  - `get_contact_photo` / `set_contact_photo` -- contact photo management
  - `list_event_instances` -- recurring event instance management
  - Task recurrence support on `create_task` and `update_task`
- **10 Outlook gap features** (Phase 1):
  - `get_automatic_replies` / `set_automatic_replies` -- out-of-office settings
  - `get_mailbox_settings` / `update_mailbox_settings` -- timezone, language, date/time format
  - `list_categories` / `create_category` / `prepare_delete_category` / `confirm_delete_category` -- master category management
  - `list_focused_overrides` / `create_focused_override` / `prepare_delete_focused_override` / `confirm_delete_focused_override` -- focused inbox sender classification
  - `get_mail_tips` -- pre-send recipient checks (OOF, mailbox full, delivery restrictions)
  - `get_message_headers` / `get_message_mime` -- email header inspection and raw MIME export
  - `list_calendar_groups` / `create_calendar_group` -- calendar group organization
  - `list_calendar_permissions` / `create_calendar_permission` / `prepare_delete_calendar_permission` / `confirm_delete_calendar_permission` -- calendar sharing
  - `list_room_lists` / `list_rooms` -- meeting room discovery
  - Online meeting support on `create_event` and `update_event` (Teams/Skype links)
- **M365 OAuth scopes** for Teams, People, Planner, and Presence (preparing for Phase 2+)

## [v1.5.0] - 2026-02-26

### Added
- **`body_file` parameter** on `create_draft` and `prepare_send_email`: path to a file containing the email body so the server reads it from disk instead of receiving it in the MCP payload. Avoids transport size limits for large HTML (e.g. with embedded images). Either `body` or `body_file` is required.
- **`inline_images` on `create_draft`**: array of `{ file_path, content_id }` to attach images as inline parts; reference in HTML via `<img src="cid:content_id">` to avoid embedding base64 in the JSON body.
- **`uploadInlineAttachment()`** in Graph attachments helper: uploads a file as an inline attachment with `isInline` and `contentId`, MIME type from extension, 3MB max per image.

## [v1.3.0] - 2026-02-24

### Added
- **Graph API onboarding flow**: First-time users are now guided through authentication automatically
  - **Inline auth on first tool call**: When unauthenticated, the server triggers Microsoft's device code flow automatically instead of returning an error
  - **CLI `auth` subcommand**: `npx @jbctechsolutions/mcp-office365 auth` for standalone pre-authentication, `--status` to check auth state, `--logout` to sign out
  - **Auth mutex**: Concurrent tool calls during authentication safely coalesce into a single auth flow
- **Reply/forward as draft tools**: 2 new tools (72 → 74 total)
  - `reply_as_draft` — Create a reply (or reply-all) as an editable draft
  - `forward_as_draft` — Create a forward as an editable draft
  - Both return a `draft_id` for use with existing `update_draft` and `prepare_send_draft` tools

## [v1.2.1] - 2026-02-24

### Changed
- **Documentation overhaul**: Updated README to reflect v1.2.0 capabilities — 72 tools, full Graph API write operations, removed outdated "read-only" and "beta" references
- Updated Graph API permissions documentation (`Contacts.ReadWrite`, `Tasks.ReadWrite`)
- Updated security model documentation to reflect read/write access with two-phase approval
- Fixed CHANGELOG comparison links for all versions

## [v1.2.0] - 2026-02-23

### Added
- **Graph API write operations**: 34 new tools (38 → 72 total) across 5 categories:
  - **Mail send/draft tools**: Create, update, and send drafts; reply, reply-all, and forward messages with two-phase approval for send operations
  - **Attachment tools**: List, download, and upload attachments with automatic integration into draft creation and email sending workflows
  - **Calendar write tools**: Create, update, and delete events; respond to invitations (accept/decline/tentative) with two-phase approval for destructive operations
  - **Contact write tools**: Create, update, and delete contacts with full field mapping (name, email, phone, address) and two-phase delete approval
  - **Task write tools**: Create, update, complete, and delete tasks; create task lists with two-phase delete approval
- All write operations use the existing approval token pattern with TOCTOU hash protection for destructive operations
- 700+ new tests (1338 total) with Graph API test coverage improved to 88%

## [v1.1.8] - 2026-02-23

### Fixed
- **Graph API event/task times off by timezone offset**: `dateTimeTimeZoneToTimestamp()` ignored the `timeZone` field from Graph API `DateTimeTimeZone` objects. DateTime strings without a `Z` suffix (e.g. `"2026-02-23T16:00:00.0000000"`) were parsed as local time instead of UTC, shifting events by the local timezone offset (e.g. 5 hours in EST). Now appends `Z` when `timeZone` is `"UTC"`.

## [v1.1.7] - 2026-02-23

### Fixed
- **Graph API email/task timestamps**: Fixed `timeReceived`, `timeSent`, `dueDate`, and `startDate` showing dates 31 years in the future (2057 instead of 2026) due to Apple epoch offset being applied to Graph API Unix timestamps.
- **All Graph API timestamps now in local timezone**: Replaced UTC (`Z` suffix) with local timezone offset (e.g. `-05:00`) across events, emails, and tasks for human-readable dates.

### Added
- `unixTimestampToLocalIso()` utility function that converts Unix timestamps to ISO 8601 strings with local timezone offset.

## [v1.1.6] - 2026-02-23

### Fixed
- **Graph API event titles**: Events now display correct titles from `event.subject` instead of `null`. Added `subject` field to `EventRow` interface and populated it in all backends (Graph mapper, AppleScript adapter, SQL queries).
- **Graph API event dates**: Events now show correct dates (2026) instead of dates 31 years in the future (2057). Created `transformGraphEventRow()` with `unixTimestampToIso()` to avoid applying the Apple epoch offset to Graph API Unix timestamps.

### Added
- `unixTimestampToIso()` utility function for converting Unix timestamps to ISO strings without Apple epoch adjustment.
- 7 new unit tests covering event subject mapping and Unix timestamp conversion.

## [v1.1.5] - 2026-02-23

### Added
- **Graph API contract tests**: Added 46 tests verifying every API call uses correct URLs, HTTP methods, request bodies, query parameters, well-known folder names, and OData operators against the Microsoft Graph v1.0 documentation.

## [v1.1.4] - 2026-02-23

### Fixed
- **Graph API Event queries**: Fixed invalid `isRecurrence` property in `$select` strings causing `GRAPH_ERROR` when listing or fetching events. Changed to correct property name `recurrence`.

### Added
- **Graph API field validation tests**: Added 19 contract tests verifying all `$select` fields across every Graph API endpoint match valid Microsoft Graph v1.0 property names.

## [1.1.0] - 2026-02-08

### Added
- **Attachment Listing**: New `list_attachments` tool to retrieve attachment metadata (name, size, content type) for any email
- **Attachment Downloading**: New `download_attachment` tool to save email attachments to local disk
- **Inline Image Support**: `send_email` now supports `inline_images` parameter for embedding images in HTML email bodies via content IDs
- **Attachment Metadata in Emails**: `get_email` now includes `attachments` array with full metadata when the email has attachments
- **Attachment Error Handling**: New `AttachmentTooLargeError` and `AttachmentSaveError` error classes with 25 MB size limit enforcement

### Changed
- Enhanced AppleScript `getMessage` to return detailed attachment metadata (index, name, size, content type)
- Extended `Email` interface with optional `attachments: AttachmentInfo[]` field
- Updated `send_email` tool schema to accept `inline_images` array

## [1.0.3] - 2026-02-06

### Fixed
- **npx/Symlink Execution**: Fixed server not responding when run via npx or npm bin symlinks
  - Improved `isMainModule` check to handle symlinks, npx, and various execution contexts
  - Server now correctly initializes in all execution environments

## [1.0.2] - 2026-02-06

### Changed
- **CI/CD Improvements**
  - Enable automatic npm publishing via trusted publisher (OIDC)
  - Remove token-based authentication in favor of provenance-based publishing
  - Fix macOS compatibility in changelog extraction script

## [1.0.1] - 2026-02-06

### Fixed
- **npx Installation**: Fixed bin file not being executable when installed via npx
  - Added `chmod +x dist/index.js` to build script
  - Added executable verification step to CI/CD workflows
  - TypeScript compiler doesn't preserve executable permissions, now explicitly set after build

## [1.0.0] - 2026-02-03

### Added
- **Dual Backend Architecture**
  - AppleScript backend for classic Outlook for Mac
  - Microsoft Graph API backend for new Outlook

- **Mail Tools**
  - List mail folders
  - List, search, and get emails
  - Unread count by folder
  - Send email (AppleScript backend only)

- **Calendar Tools**
  - List calendars
  - List, search, and get events
  - Create, update, and delete events (AppleScript backend only)
  - RSVP to meeting invitations (AppleScript backend only)

- **Contact Tools**
  - List contacts
  - Search contacts
  - Get contact details

- **Task Tools**
  - List tasks
  - Search tasks
  - Get task details

- **Note Tools** (AppleScript backend only)
  - List notes
  - Search notes
  - Get note content

- **Account Management**
  - List all configured accounts
  - Get account details

- **Advanced Features**
  - Mailbox organization with two-phase approval system
  - Comprehensive error handling (24 specialized error classes)
  - Device code flow authentication for Graph API
  - Token caching and automatic refresh (`~/.outlook-mcp/tokens.json`)
  - Multi-account support

- **Development**
  - Comprehensive test suite (37 test files, 80% coverage threshold)
  - Strict TypeScript and ESLint configuration
  - Unit, integration, and E2E tests

### Known Limitations
- **Graph API Backend**
  - Notes not available (Microsoft Graph API limitation)
  - All other read/write operations fully implemented as of v1.2.0

- **Platform Limitations**
  - AppleScript backend does not support Google accounts (macOS limitation)
  - Graph API backend does not support Notes (Microsoft Graph limitation)
  - Requires macOS for AppleScript backend

- **Authentication**
  - Graph API requires Azure AD app registration
  - Shared public client ID provided for quick-start
  - Users can create custom Azure AD apps for production use

### Security
- Secure token storage with restrictive file permissions (0o600)
- Environment variable configuration for sensitive data
- No hardcoded credentials
- Two-phase approval system for destructive operations

---

[Unreleased]: https://github.com/jbctechsolutions/mcp-office365/compare/v4.4.0...HEAD
[4.4.0]: https://github.com/jbctechsolutions/mcp-office365/compare/v4.3.0...v4.4.0
[v2.5.0]: https://github.com/jbctechsolutions/mcp-office365/compare/v2.4.0...v2.5.0
[v2.4.0]: https://github.com/jbctechsolutions/mcp-office365/compare/v2.3.0...v2.4.0
[v2.3.0]: https://github.com/jbctechsolutions/mcp-office365/compare/v2.2.0...v2.3.0
[v2.2.0]: https://github.com/jbctechsolutions/mcp-office365/compare/v2.1.0...v2.2.0
[v2.1.0]: https://github.com/jbctechsolutions/mcp-office365/compare/v2.0.0...v2.1.0
[v2.0.0]: https://github.com/jbctechsolutions/mcp-office365/compare/v1.5.0...v2.0.0
[v1.3.0]: https://github.com/jbctechsolutions/mcp-office365/compare/v1.2.1...v1.3.0
[v1.2.1]: https://github.com/jbctechsolutions/mcp-office365/compare/v1.2.0...v1.2.1
[v1.2.0]: https://github.com/jbctechsolutions/mcp-office365/compare/v1.1.8...v1.2.0
[v1.1.8]: https://github.com/jbctechsolutions/mcp-office365/compare/v1.1.7...v1.1.8
[v1.1.7]: https://github.com/jbctechsolutions/mcp-office365/compare/v1.1.6...v1.1.7
[v1.1.6]: https://github.com/jbctechsolutions/mcp-office365/compare/v1.1.5...v1.1.6
[v1.1.5]: https://github.com/jbctechsolutions/mcp-office365/compare/v1.1.4...v1.1.5
[v1.1.4]: https://github.com/jbctechsolutions/mcp-office365/compare/v1.1.0...v1.1.4
[1.1.0]: https://github.com/jbctechsolutions/mcp-office365/compare/v1.0.3...v1.1.0
[1.0.3]: https://github.com/jbctechsolutions/mcp-office365/compare/v1.0.2...v1.0.3
[1.0.2]: https://github.com/jbctechsolutions/mcp-office365/compare/v1.0.1...v1.0.2
[1.0.1]: https://github.com/jbctechsolutions/mcp-office365/compare/v1.0.0...v1.0.1
[1.0.0]: https://github.com/jbctechsolutions/mcp-office365/releases/tag/v1.0.0
