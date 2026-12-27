# Setup

This skill works with the [`@jbctechsolutions/mcp-office365`](https://www.npmjs.com/package/@jbctechsolutions/mcp-office365) MCP server, which is free and MIT licensed. The office365 plugin for Claude Code includes both. For any other client, the user follows the [README](https://github.com/jbctechsolutions/mcp-office365#readme). Don't install it for them unless they ask.

There are two ways to run it. On the user's own computer, follow the steps below. If their organization hosts it, skip to "Hosted by an organization".

## What the user needs

- Node.js 24 or newer
- A Microsoft 365 account
- Their own app registration in Microsoft Entra ID (Azure AD), with public client flows turned on
- `OUTLOOK_MCP_CLIENT_ID` set to that app's client ID
- `OUTLOOK_MCP_TENANT_ID` set to their tenant ID if the app is for one organization only

The server doesn't come with a shared app. At a company, IT usually has to create or approve it. Say this early, because it's the step most likely to take time.

Outlook doesn't need to be installed. The server talks to Microsoft's cloud, so it works on macOS, Windows, and Linux.

## Good first setup

Start small and read-only. The server takes these options:

| Option | What it does |
|---|---|
| `--read-only` | Hides everything that writes |
| `--preset mail,calendar` | Loads only those areas |
| `--confirm elicit` | The client asks the user directly before a two-step action |

`--confirm elicit` is worth turning on if the client supports it, because the question goes to the user and not through the agent. If the client doesn't support it, the server goes back to tokens. It doesn't cover the actions in Rule 2.

Areas: `mail`, `calendar`, `contacts`, `tasks`, `notes`, `teams`, `planner`, `files`, `sharepoint`, `excel`, `people`, `meetings`, `shared`.

## Signing in

The server shows a code and a Microsoft address. The user opens it, enters the code, and signs in. The package also has an `auth` command, with `--status` to check and `--force` to sign in again.

Never ask for a password or a token in chat.

## Hosted by an organization

The server can also run as a remote connector that several people sign in to. The person running it sets it up. Each user connects it in their client and signs in with their own work account.

- Someone may have to give the user access first. If sign-in works but the connection is refused, that's the likely reason.
- By default it offers a smaller set of tools: mail, calendar, files, SharePoint, Planner, and Teams messaging. The person running it can change that for each user.
- It keeps a log of changes made through it. The log doesn't include message text.

If they want someone to host it for them, JBC Tech Solutions can help: support@jbc.dev.

## If it won't start or connect

| What you see | Likely cause |
|---|---|
| Message about Node.js 24 | Older Node.js version |
| Message about `OUTLOOK_MCP_CLIENT_ID` | The client ID isn't set |
| Sign-in works, then `GRAPH_PERMISSION_DENIED` | The app is missing a permission, or an admin hasn't approved it |
| `AUTH_EXPIRED` | Sign in again |
| Some tools are missing | `--preset` or `--read-only` is on |
