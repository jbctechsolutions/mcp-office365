# Remote connector — operating guide

What to watch once the remote connector has real users, how to review the audit
trail, and how to add, remove, or limit a user.

Related: [`deployment.md`](./deployment.md) (infrastructure),
[`provisioning.md`](./provisioning.md) (Entra setup and access),
[`user-guide.md`](./user-guide.md) (what your users get).

Start with a few users, added one or two at a time, for long enough to see normal
weekly use. Throttling, sign-in policy, and whether the default tool list fits are
all things that only show up in real use.

---

## What to watch

| Watch | Why | Signal / where |
|-------|-----|----------------|
| **Auth failure rate / 401 spikes** | A healthy deployment has near-zero auth failures after setup. A spike means expired sessions, a CA change, or a token/audience problem. | Server logs emit `auth denied: reason=…` (no token material). Watch for a rising rate or a sudden cluster. |
| **Security denials** | Guests/non-members and deny-listed users must be rejected. Confirm every denial is *expected*. | `reason=not_member` / `deny_listed` in logs. Review periodically. |
| **Graph throttling ("service busy")** | All users share **one** app registration, so throttling is pooled — one heavy user can slow everyone. This is the main limit on growth. | Users reporting "service busy" / retry errors; `THROTTLED`/`GRAPH_RATE_LIMITED` envelopes. Note frequency and which tools. |
| **Long-running tool timeouts** | claude.ai enforces a ~300s tool timeout; large uploads/downloads can exceed it. | Users reporting hung/failed large transfers. Download tools are excluded from the default surface for this reason — confirm that holds. |
| **Session keepalive / disconnects** | A known SDK keepalive issue can drop sessions behind ingress. | Users reporting the connector "dropping" mid-task; reconnect frequency. Stateless mode reduces exposure — verify in practice. |
| **OBO credential health** | Cert/secret expiry is a **total outage** (`AADSTS7000222`) for everyone at once. | Watch for a sudden all-users failure; keep the expiry reminder (deployment §6). |
| **Audit trail completeness** | Every write must be attributable. | Run `node dist/index.js audit --user <oid>` and confirm writes reconstruct correctly (see below). |
| **Store health** | A degraded store would disable the deny-list + audit. | The server refuses to serve on a degraded store, so this shows as a failed deploy / failing `/healthz` — confirm `/healthz` stays green. |

### Audit review step

Periodically, run the audit CLI on the deployment host:

```bash
node dist/index.js audit                 # all write/destructive actions, newest first
node dist/index.js audit --user <oid>    # one user (Entra oid; from the logs/report)
node dist/index.js audit --since 2026-07-01
```

Each row is `time · oid · tool · phase · outcome · target · link`. A `prepare`
row and its `confirm` row share an approval-token **link**, so you can trace a
two-phase action end to end. Confirm the writes match what users report doing,
and that nothing unexpected appears.

### Measuring usage

Each tool call that needs a new Graph token shows up in the Entra sign-in logs for
the API app. Those exchanges are **non-interactive** sign-ins, and the default
`/auditLogs/signIns` query returns only interactive ones, so the wrong query
returns an empty result that looks like nobody used the connector:

```bash
az rest --method GET --url "https://graph.microsoft.com/beta/auditLogs/signIns?\$filter=appId eq '<api-app-id>' and signInEventTypes/any(t: t eq 'nonInteractiveUser') and createdDateTime ge <start-date>T00:00:00Z&\$top=500" \
  --query "value[].{time:createdDateTime,user:userPrincipalName,code:status.errorCode}" -o json
```

Entra keeps sign-in logs for 7 days on the Free tier.

---

## Prompt injection

A `prepare_*` then `confirm_*` action can be driven by content the model read, so a
malicious email or channel post can *propose* an action. Three things stand in the
way: the approval prompt in the client, the curated tool surface, and the audit
trail. Decide whether that is enough for your data before you add users, and again
before you widen the surface. Sending in Teams deserves particular thought, because
a post goes out under someone's name to people who will read it.

---

## Operating

- **Add a user:** add them to the connector access group (provisioning Step 2),
  and **record their Entra oid** — revocation takes the oid, so not having it on
  file is what turns an urgent offboard into a directory lookup under pressure.
  (`az ad user show --id <upn> --query id -o tsv` if you need to recover one.)
- **Remove a user now:** `node dist/index.js revoke <oid>`
  (deny-lists + purges their server-side state) **and** remove them from the
  access group. Neither step alone is sufficient, and removing the connector in
  claude.ai does **not** clear server state.
- **Narrow a user's tools:** edit the entitlement config (hot-reloaded, no
  restart).
- **Incident (all users failing):** check `/healthz`, then the OBO credential
  (`AADSTS7000222` = expired cert → rotate per deployment §6), then Graph status.
