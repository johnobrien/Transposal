# Transposal

> ⚠️ **Early development.** Transposal is in the design / feasibility stage — there is no product code here yet. This repo currently holds a single diagnostic script (documented below) used to validate a key technical assumption before the build begins.

Transposal is a planned **open-source Windows 11 utility** that turns selected text into Microsoft Outlook items. You highlight text in any app, trigger Transposal with a global hotkey, and it uses **Claude (Anthropic API)** to parse the text into the right fields and create an Outlook **Contact**, **Meeting**, or **Task** via the **Microsoft Graph API** — with a preview/edit step before anything is created.

## `consent_test.py`

The biggest open question for Transposal is **OAuth consent**. Creating Outlook items through Microsoft Graph requires delegated mailbox write permissions — `Calendars.ReadWrite`, `Contacts.ReadWrite`, and `Tasks.ReadWrite` — and many organizations require an administrator to approve third-party apps that request those scopes. Before investing in the build, it's worth finding out whether a given account can **self-consent** or will hit an **"admin approval required"** wall.

`consent_test.py` is a ~10-minute probe that answers exactly that. It uses the OAuth **device-code flow** to request those scopes against your account and reports whether you could consent yourself. **It only requests a token — it never reads, creates, or modifies anything in your mailbox.**

### Setup

1. Install the one dependency:

   ```bash
   pip install msal
   ```

2. Register a throwaway Azure app (use a **personal** Microsoft account — a locked-down work login likely blocks app registration):
   - Go to <https://entra.microsoft.com> → **Microsoft Entra ID → App registrations → New registration**.
   - **Supported account types:** *Accounts in any organizational directory (multitenant) and personal Microsoft accounts*.
   - Leave the redirect URI blank and register.
   - Copy the **Application (client) ID**.
   - Open **Authentication → Advanced settings** and set **Allow public client flows → Yes**, then save. *(Device-code flow won't work without this.)*

3. Paste the Client ID into the `CLIENT_ID` constant at the top of `consent_test.py`.

### Run

```bash
python consent_test.py
```

Sign in with the **work account you want to test** when prompted.

### Interpreting the result

| What you see | Meaning |
|---|---|
| A consent screen with an **Accept** button you can click → `[SUCCESS]` | Your tenant **allows self-consent**. Transposal can run on that account with no admin involvement. |
| **"Need admin approval" / "approval required"** → `[NO TOKEN]` | Your tenant **requires admin consent** — you'd have to ask IT, who could decline. |

### Cleanup

When you're done, delete the throwaway app registration in Entra.

## License

[MIT](LICENSE)
