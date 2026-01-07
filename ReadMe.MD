# @instago/outlook

Send Outlook mail through Microsoft Graph without hand-coding requests. Reuse your Graph credentials and call a single function to email recipients with optional attachments.

- Version: 1.0.0
- Entry: index.js
- Exports: `{ send }`
- Dependencies: `graph@1.0.0`, `b64@1.0.0`, `json@1.0.0`, `log@1.0.0`, `env@1.0.0`, `sys.storage.get` (for attachments), `sys.http.fetch`
- Env: supply Graph creds via `graph@1.0.0` (tenant/clientId/clientSecret/refreshToken or accessToken)

## API
- `send({ to, subject, html?, text?, attachments?, userId?, saveToSentItems?, auth?, debug?, workflow? })`
  - `attachments`: `[{ name, path? | dataBase64? | contentBytesBase64?, contentType? }]`
  - If `userId` provided, uses `/users/{id}/sendMail`; otherwise `/me/sendMail`.

## Example
```js
const graph = require('graph@1.0.0');
const outlook = require('outlook@1.0.0');

graph.configure({
  tenant: env.graph.tenant,
  clientId: env.graph.clientId,
  clientSecret: env.graph.clientSecret,
  refreshToken: env.graph.refreshToken
});

await outlook.send({
  to: 'user@example.com',
  subject: 'Hello from workflow',
  text: 'Plain text body'
});
```

## Notes
- Uses Graph under the hood; ensure the account has mail.send permissions.
- Returns `{ ok, data|error, status }`. Attachments can be provided from storage paths or base64; pass `workflow: true` to opt out.
