# Outlook Classic Automation Tests
Automates Outlook Classic account configuration using C# + Redemption + NUnit.

## What this does
- Adds a new IMAP email account to Outlook
- Logs in with the test user credentials
- Verifies the Inbox is accessible

## Requirements
- Windows 10/11
- Outlook Classic (not the new Outlook)
- .NET 8 SDK
- Redemption DLL (free evaluation from https://www.dimastr.com/redemption/)

## Setup — before you run

### 1. Register Redemption
Open Command Prompt as Administrator and run:
```
regsvr32 "C:\libs\Redemption\redemption.dll"
```

### 2. Set your password as an environment variable
Open PowerShell and run:
```
[System.Environment]::SetEnvironmentVariable("OUTLOOK_TEST_PASSWORD", "yourpassword", "User")
```
Close and reopen VS Code after this.

### 3. Update TestConfig
Open `OutlookAccountConfigTests.cs` and update these values
in the `TestConfig` class at the top of the file:

| Field | What to change it to |
|---|---|
| `DisplayName` | Your name |
| `EmailAddress` | Your test email address |
| `ImapServer` | Your IMAP server (e.g. imap.gmail.com) |
| `SmtpServer` | Your SMTP server (e.g. smtp.gmail.com) |

### 4. Build and run
```
dotnet build
dotnet test --logger "console;verbosity=detailed"
```

## Common IMAP / SMTP servers

| Provider | IMAP server | SMTP server |
|---|---|---|
| Gmail | imap.gmail.com | smtp.gmail.com |
| Outlook.com | imap-mail.outlook.com | smtp-mail.outlook.com |
| Yahoo | imap.mail.yahoo.com | smtp.mail.yahoo.com |
| Company email | Ask your IT team | Ask your IT team |

## Note on password safety
Never put your real password in the code.
Always use the environment variable approach described in Step 2 above.