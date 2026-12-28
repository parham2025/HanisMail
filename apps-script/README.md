# HanisMail Gmail relay

This folder contains the backend for HanisMail. It is separate from the single-file HTML app so the script can be reviewed, versioned, and deployed independently.

## What is fixed in version 2

- Inbox, Starred, Sent, Drafts, Archive, Spam, Trash, and All Mail use explicit Gmail search scopes instead of mixing thread and folder states.
- Drafts have their own list/get/create/update/send/discard actions.
- Replies use the selected Gmail message and preserve HTML and plain-text bodies; reply-all query booleans are parsed correctly (`"false"` is not truthy).
- Read/unread and star operations are applied consistently to the whole thread.
- JSONP callbacks are validated; errors have stable codes and no stack traces.
- `doPost` is available for server-side clients, while the HTML app uses JSONP for browser compatibility with Apps Script.

## Deploy once per Google account

Apps Script runs as **one** Google account. To connect several Gmail accounts in HanisMail, create one deployment for each account (or use separate Apps Script projects). HanisMail stores those deployment URLs and can refresh/switch between them.

1. Open [script.google.com](https://script.google.com) and create a new project.
2. Replace the editor content with `Code.gs`.
3. Add `appsscript.json` as the project manifest (or paste its `oauthScopes` into **Project Settings → Scopes**). The GmailApp service uses the full `https://mail.google.com/` scope; the granular Gmail API scopes are not a drop-in replacement for this service. `userinfo.email` is included so the profile action can identify the deploying account.
4. Save the project and authorize the requested Gmail scopes.
5. Choose **Deploy → New deployment → Web app**.
6. Set **Execute as** to **Me** and **Who has access** to **Anyone** (or another access level appropriate for your deployment).
7. Deploy and copy the URL ending in `/exec`.
8. Open that URL with `?action=profile` in a browser. It should return the authorized email address.
9. Paste the `/exec` URL into **HanisMail → Accounts → Add Gmail account**.

> Use `/exec`, not `/dev`. After changing the code, deploy a **new version**; an existing web-app deployment continues to run the old version.

## Browser/API actions

All actions accept query parameters. Add `callback=yourFunctionName` for JSONP, or omit it for JSON.

| Action | Important parameters |
| --- | --- |
| `ping` | None |
| `profile` | None |
| `counts` | None |
| `list` | `folder`, `q`, `start`, `max` |
| `get` | `threadId`, or `draftId` |
| `send` | `to`, `subject`, `body` (or `plainBody`), optional `cc`, `bcc`, `mode=reply`, `threadId`, `messageId` |
| `modify` | `threadId`, `op` (`archive`, `inbox`, `spam`, `trash`, `read`, `unread`, `star`, `unstar`, `notSpam`) |
| `saveDraft` / `createDraft` | `to`, `subject`, `body` (or `plainBody`), optional `draftId`, `cc`, `bcc` |
| `updateDraft` | `draftId` plus draft fields |
| `sendDraft` | `draftId` |
| `discardDraft` | `draftId` |

Example:

```text
https://script.google.com/macros/s/YOUR_DEPLOYMENT_ID/exec?action=profile
```

## Compatibility with an existing ClayMail relay

The single-file app still accepts the original ClayMail `/exec` deployment; you do not need to replace a working connection. The compatibility layer keeps the legacy `profile`, `counts`, `list`, `get`, `send`, and `modify` calls, sends both `body` and `plainBody`, and maps **Not spam** to the legacy `inbox` operation.

The original ClayMail relay has no draft-specific actions and returns only an unread-inbox count. Gmail draft create/edit/send/delete therefore needs this version 2 relay. When a legacy connection is used, draft text is preserved as a local draft on the device and the app says so instead of claiming that Gmail saved it. Legacy list rows also do not include folder metadata; the new relay provides that metadata for more accurate Starred/All Mail actions.

After changing `Code.gs`, deploy a **new version** of the web app so the `/exec` URL runs the updated code.

## Security notes

The web app necessarily has access to the Gmail account it is deployed as. Keep the deployment URL private if you do not want anyone to be able to call it. Do not put Google credentials or OAuth tokens in the HTML file or in repository files. Gmail permanent deletion is intentionally not exposed by this GmailApp-based relay; messages are moved to Trash instead.
