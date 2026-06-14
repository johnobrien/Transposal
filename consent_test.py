#!/usr/bin/env python3
"""
Transposal consent probe
=========================
Goal: find out whether YOU can self-consent to the Microsoft Graph mailbox
write scopes Transposal needs on your work account, or whether your tenant
forces "admin approval required" (which your IT department could decline).

This uses the OAuth *device code* flow: the script prints a code, you open a
browser, sign in with your work account, and watch what the consent screen
says. Nothing is created or modified in your mailbox — it only requests a token.

--------------------------------------------------------------------------
ONE-TIME SETUP (about 5 minutes)
--------------------------------------------------------------------------
1. Install the dependency:
       pip install msal

2. Register a throwaway Azure app (do NOT use a locked-down work login for this
   part; it likely blocks app registration — use a PERSONAL Microsoft account):
     a. Go to  https://entra.microsoft.com  (or portal.azure.com) and sign in
        with a personal Microsoft account.
     b. Microsoft Entra ID  ->  App registrations  ->  + New registration.
     c. Name:  Transposal Consent Test
     d. Supported account types:  "Accounts in any organizational directory
        (Any Microsoft Entra ID tenant - Multitenant) and personal Microsoft
        accounts"   <-- multitenant is REQUIRED so your work account can sign in.
     e. Redirect URI: leave blank.  Click Register.
     f. Copy the "Application (client) ID" and paste it into CLIENT_ID below.
     g. Open the "Authentication" blade  ->  scroll to "Advanced settings"  ->
        set "Allow public client flows" to YES  ->  Save.
        (Device-code flow will NOT work without this.)

3. Run it:
       python consent_test.py
   When prompted, sign in with the WORK account you want to test.

--------------------------------------------------------------------------
HOW TO READ THE RESULT
--------------------------------------------------------------------------
In the browser, after you sign in, watch for:
  * A normal consent screen listing Calendars/Contacts/Tasks with an "Accept"
    button you can click            -> SELF-CONSENT ALLOWED (great news)
  * "Need admin approval" / "approval required, ask your admin"
                                    -> ADMIN CONSENT REQUIRED (IT decides)

The script also prints a clear SUCCESS / NO-TOKEN summary at the end.

--------------------------------------------------------------------------
CLEANUP
--------------------------------------------------------------------------
When done, delete the "Transposal Consent Test" app registration in Entra.
"""

import json
import urllib.error
import urllib.request

import msal

# 1) Paste the Application (client) ID from your throwaway app registration:
CLIENT_ID = "PASTE_CLIENT_ID_HERE"

# Work/school accounts only (the account you want to test lives here):
AUTHORITY = "https://login.microsoftonline.com/organizations"

# The exact higher-impact delegated scopes Transposal would need:
SCOPES = ["Calendars.ReadWrite", "Contacts.ReadWrite", "Tasks.ReadWrite"]


def main() -> None:
    if CLIENT_ID == "PASTE_CLIENT_ID_HERE":
        raise SystemExit("Edit the file first: set CLIENT_ID to your app's Application (client) ID.")

    app = msal.PublicClientApplication(CLIENT_ID, authority=AUTHORITY)

    flow = app.initiate_device_flow(scopes=SCOPES)
    if "user_code" not in flow:
        raise SystemExit("Could not start device flow:\n" + json.dumps(flow, indent=2))

    print("\n" + flow["message"] + "\n")
    print("After you sign in with your work account, watch the browser:")
    print("  * an 'Accept' button you can click      -> self-consent ALLOWED")
    print("  * 'Need admin approval' / 'approval required' -> ADMIN consent required\n")

    result = app.acquire_token_by_device_flow(flow)  # blocks until you finish or it expires

    if "access_token" in result:
        print("\n[SUCCESS] You self-consented to the mailbox write scopes.")
        print("  Your tenant allows user consent for these permissions, so Transposal")
        print("  can run on this account with NO admin approval needed.")
        print("  Scopes actually granted:", result.get("scope"))

        # Prove the token really works against the mailbox:
        req = urllib.request.Request(
            "https://graph.microsoft.com/v1.0/me",
            headers={"Authorization": "Bearer " + result["access_token"]},
        )
        try:
            with urllib.request.urlopen(req) as resp:
                me = json.load(resp)
            who = me.get("userPrincipalName") or me.get("mail") or "?"
            print(f"  Verified as: {me.get('displayName')} <{who}>")
        except urllib.error.HTTPError as exc:
            print("  (Token obtained, but the test Graph call returned:", exc.code, exc.reason, ")")
    else:
        print("\n[NO TOKEN] You could NOT self-consent.")
        print("  error:", result.get("error"))
        desc = (result.get("error_description") or "").splitlines()
        print("  description:", desc[0] if desc else "(none)")
        print("\n  This almost certainly means your tenant requires ADMIN consent for these")
        print("  scopes -- i.e. you'd have to ask IT, and they could decline.")


if __name__ == "__main__":
    main()
