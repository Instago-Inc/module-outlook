# module/outlook - V8 module

Send Outlook emails with a small, focused helper that keeps workflows simple. It handles message construction and attachments so you can concentrate on the content.

This module is designed for Instago's V8 runtime. Learn more at https://instago.ai.

## Technical reference

### Exports
- `send({ to, subject, html, text, attachments, userId, saveToSentItems, auth, debug, workflow })`

### Usage
- `to` can be a string email or an array of emails.
- `html` takes precedence when provided; otherwise `text` is used.
- `attachments` entries accept `{ name, path | dataBase64 | contentBytesBase64, contentType }`.
- `userId` routes the message to `/users/{userId}/sendMail`; omit to send via `/me/sendMail`.
- Returns `{ ok, data, status }` on success or `{ ok, error, status }` on failure.

### Configuration
- No module-specific env keys.
- Pass `auth` when you need to override Graph auth handling for this call.

### Examples

Send a basic email
```js
const outlook = require('outlook@latest');

await outlook.send({
  to: 'user@example.com',
  subject: 'Hello from workflow',
  text: 'Plain text body'
});
```

Send with HTML and an attachment from storage
```js
const outlook = require('outlook@latest');

await outlook.send({
  to: ['user@example.com'],
  subject: 'Report',
  html: '<strong>See attached.</strong>',
  attachments: [
    { name: 'report.pdf', path: 'reports/report.pdf', contentType: 'application/pdf' }
  ]
});
```
