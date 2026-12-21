# Install TenderPilot in a private Google Sheet

Use a desktop browser as the owner. Keep the spreadsheet and its bound script private. Editors can access script properties and change code that runs under your account. GmailApp requests broad Gmail access for searches, thread checks and sending. Review the code and permissions before authorizing. The offline demo works without granting any permissions.

## Install

1. Save a private backup of the current script. For a new installation create a blank Google Sheet. For an existing installation use the original private sheet.
2. Open **Extensions → Apps Script**. Replace the contents of **Code.gs** with the whole script. Avoid duplicate functions in other script files. Save. The public edition uses a neutral signature and example contacts. Customize the PITCH array before any real outreach. The Pitch sheet is a reference. Editing its cells does not alter sent mail.
3. For a blank spreadsheet run **setup** once. If you already have the bilingual Start here, Examples, Prospects, Live and Pitch tabs, skip this step. The owner profile remains in Start here.
4. Run **setupMail**, authorize the permissions you accept and reload the spreadsheet. Initial setup copies only company names from Prospects. Existing Mail rows are preserved on repeat setup. Add future contacts directly to Mail.
5. Choose **TenderPilot Mail → 1  Send sample to me**. This sends a fictional report to the owner via Gmail and checks access to Gmail search. Confirm both columns and the signature. A failed sample must be resolved before activation.
6. Optional AI uses the existing **CF_ACCOUNT_ID** and **CF_API_TOKEN** in Apps Script project settings under Script properties. Use a limited Workers AI token on a Workers Free account. Never paste values into source, screenshots or GitHub. Leave both blank to skip AI. Use **Tender Pilot → Test AI connection** to check it. Any other AI usage on the same account shares the free allocation.
7. Choose **TenderPilot Mail → 2  Start daily mail** only when ready. The daily customer check is scheduled in the 10:00–11:00 Budapest hour. It includes previously approved contacts. The private owner schedule has its own switch and runs in the 08:00–09:00 hour when enabled. The owner schedule is optional.

## First controlled test

Use a second inbox you control for the first contact test. Gmail aliases of the owner do not qualify. Approving a first message really sends it. Keep the active contact list empty if you only want the sample.

| Mail columns | What to enter |
| --- | --- |
| A and B | Company name and one email address, as plain values |
| C and D | Optional whole numbers in both fields. Enter combined net cleaning revenue in HUF for the three closed years and documented reference area in m² for the past 36 months. Leave both blank for general alerts. |
| E through H | Generated status, timestamp, next step and reference. Use menu actions to change the workflow. |

1. Select the contact row. Choose **Review & send first**. Verify the destination, both language versions, price, signature and reminder. The sample pitch offers 14 free days followed by a proposed HUF 2,990 monthly price. Use it only if it matches your offer and you have permission to contact this recipient. Choose **No** to cancel. **Yes sends the first email immediately** and approves that exact reminder.
2. Reply from the test inbox. Once the reply is visible in Gmail, choose **Run due mail now**. This also processes other approved contacts, so use it during isolation testing only. Check that the row changes to **Review**. No customer reply goes to Cloudflare. Do not rely on the script to infer consent or handle an objection for you.
3. If the recipient explicitly wants reports, use **Approve 14-day trial** or **Approve ongoing reports**. You can also approve a subscriber directly without a pitch. A trial lasts 14 × 24 hours from the first trial approval. Renewing a paused trial preserves that deadline. No automatic conversion, payment or billing occurs.
4. Reports go out on a later check when there is new or changed reportable content. A prior send on the same Budapest date can defer delivery. Compare with **Tender Pilot → Refresh live** if the inbox is quiet. Multi-lot, ambiguous and expired results can appear only in the private view.
5. Confirm the test results before adding a real contact. Use **Show mail status** to check the switch, last run and remaining quota.

## Operating rules and recovery

| Status or problem | Action |
| --- | --- |
| Waiting | A single reminder is due at the first successful daily check at least five days after the pitch. It is abandoned after ten days. |
| Review | Inspect Gmail for any reply, opt-out, bounce, missing sent message or manual conversation. Resolve errors and explicitly reapprove reports only when appropriate. A paused pitch never retries itself. |
| Blocked | Suppressed permanently in this installation. Use **Block selected address** for opt-outs. Keep suppression records when changing systems. |
| Check Sent | Search Gmail Sent and Drafts for the reference in column H. Inspect any draft before removing it. Use **Resolve uncertain send** after investigating. This closes the attempt without a retry and keeps affected notices in the deduplication history. |
| Closed or Expired | The outreach or trial has ended. Any continued reports need separate approval. |
| Daily checks failed | Inspect **Apps Script → Executions** and **Show mail status**. Check quota and OAuth permissions. An incomplete TED fetch stops report delivery. |
| Stop everything | Use **STOP daily mail**, then **Tender Pilot → Stop daily checks** for the separate private schedule. An email already handed to Gmail cannot be recalled. |

A changed company or profile triggers review. A new address requires new approval. Before removing or changing any address, pause or block it with the menu. Deleting a spreadsheet row does not erase per-owner properties. An address restored with the same details can retain its previous approval. Keep the owner account and installation consistent.

## Limits and failure modes

- The pilot limits approvals to 25 active contacts and checks up to 500 contact rows. It reserves five Apps Script recipients before customer sends and samples. Consumer accounts currently have a quota of 100 email recipients per day through Apps Script. Other scripts share account limits. Google may apply additional limits.
- Each customer batch fetches fresh TED data and analyzes each selected public notice once across recipients. The separate owner refresh can also call AI. Each refresh allows up to eight AI excerpt requests. The reminder generator attempts one generic bilingual question per Budapest day when preparing outreach. It uses the approved fixed text on failure. The AI connection test uses an additional request. Calls and Cloudflare Neurons are different units.
- Workers Free includes 10,000 Neurons per day across the account. Remaining on Free avoids paid overages. Paid plans can incur costs. Omit Cloudflare credentials for a deterministic reminder and general source excerpts with manual checks. Google translation is still used for live public text.
- A customer report contains up to eight unseen notices. Only one report can go to a subscriber per Budapest date. Extra notices wait for a later check, so a short deadline can be missed. The batch examines up to 24 different candidate versions. A limited history of 300 notice fingerprints per contact reduces duplicate sends.
- Gmail search and thread checks are best effort. A reply can arrive in the gap before sending. A different sender with a changed subject or an unusual delivery failure may escape detection. Check Gmail yourself for exceptions. There is no autonomous negotiation or payment processing.
- Language mismatches, missing translations and changed digits may defer a report. A valid excerpt can still be misleading outside its context. Review original conditions, currency, dates, lots, amendments and supporting documents in TED and EKR.
- Test data and successful mocks do not establish end-to-end delivery. Verify with a controlled inbox before any real outreach.

See [Google service quotas](https://developers.google.com/apps-script/guides/services/quotas), [Gmail permissions](https://developers.google.com/apps-script/reference/gmail/gmail-app), [installable triggers](https://developers.google.com/apps-script/guides/triggers/installable) and [Workers AI pricing](https://developers.cloudflare.com/workers-ai/platform/pricing/).
