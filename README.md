# MailMerge

Personalized email sender using Google Apps Script, Google Sheets, and Gmail.

## Features
- Connect a Google Sheet URL and tab name.
- Requires `Name` and `Email` headers; creates `Status` if missing.
- Personalize subject and message with `{{name}}` and `{{email}}`.
- Preview up to 30 recipients.
- Send a test email.
- Send individual emails and write Sent/Failed status to the sheet.
- Skip rows already marked Sent.
- Responsive web interface.

## Deploy
GitHub Pages cannot send Gmail from your account. Deploy the Apps Script backend as a web app:

1. Open https://script.google.com/ and create a new project.
2. Copy `Code.gs` from this repository into the Apps Script file named Code.gs.
3. Create an HTML file named exactly `Index` (Apps Script displays it as Index.html) and copy this repository's `Index.html` into it.
4. Save. Choose Deploy → New deployment → Web app.
5. Set Execute as **Me** and access to **Only myself** for personal use.
6. Deploy, authorize the Google Sheets and Gmail permissions, and open the /exec URL.

## Sheet format
First row: `Name | Email | Status`. The Status column is optional. Default tab name in the dashboard is `Students`; change it to match your sheet.

## Template example
Subject: `Hello {{name}}`

Body:
```
Hi {{name}},

How are you?

Regards,
Your Name
```

## Notes
- Emails are sent individually, not as CC/BCC.
- Test with an address you control first.
- Sent means Gmail accepted the send request, not that inbox delivery is confirmed.
- Gmail quotas and Apps Script runtime limits apply.
- Keep access restricted. Do not expose an unrestricted mail-sending endpoint.
- Only email people who expect or have consented to receive your messages.
