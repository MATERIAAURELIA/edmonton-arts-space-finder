# Switching on venue verification (about 10 minutes, once)

You'll need your Google account and your GitHub account (MATERIAAURELIA).

## 1. Make a GitHub token (lets the script update the map)
1. Go to github.com → your photo → **Settings** → **Developer settings** → **Personal access tokens** → **Fine-grained tokens** → **Generate new token**.
2. Name it `venue-verify`. Expiration: 1 year.
3. **Repository access**: *Only select repositories* → `edmonton-arts-space-finder`.
4. **Permissions** → Repository permissions → **Contents: Read and write**.
5. Generate, then copy the token (you only see it once).

## 2. Make the Google Sheet and paste the script
1. Open the Google Sheet **Arts Space Finder – Back end** (already created and shared with the editors).
2. **Extensions** → **Apps Script**.
3. Delete what's there, paste in everything from `apps-script/Code.gs`, and click **Save**.
4. Go back to the Sheet and reload it. A **Venue verify** menu appears.
5. **Venue verify** → **1. Set up**. Google asks for permission. These are your own script's permissions for Sheets, Gmail drafts, sending mail and fetching GitHub; allow them. Paste the GitHub token when asked.

## 3. Publish the script as a web app
1. In Apps Script: **Deploy** → **New deployment** → type **Web app**.
2. **Execute as: Me**. **Who has access: Anyone**. (Venues need to submit without a Google login. Every submission still needs its venue's private link, and nothing goes live until you approve it.)
3. **Deploy**, then copy the **Web app URL** (ends in `/exec`) and send it to Claude. Claude puts it into the site, and the form goes from demo mode to live.

## 4. Invite venues
1. **Venue verify** → **Make invite links**. The Links tab fills with every venue, its public email and its private link.
2. **Venue verify** → **Make Gmail drafts for invites**. This creates up to 40 drafts at a time in your Gmail and **sends nothing**. Read them, then send the ones you want.

## What happens next
- A venue opens its link, corrects its listing and submits.
- The approver (tse.shawn@gmail.com by default; change it with **Venue verify** → **Set who approves submissions**) gets an email showing exactly what changed, with **Approve and publish** and **Reject** buttons. The venue gets a short "thanks, we'll review" email. To turn that off, set `THANK_VENUE = false` at the top of the script.
- **Approve** updates the map on GitHub with a **✓ Verified by the venue · date** badge. It's live in about a minute.
- Every submission and decision is logged in the **Submissions** tab, and every change is a GitHub commit, so anything can be undone.
- "Anything else" notes (e.g. a new room) are never applied automatically. Add those by hand or ask Claude.

## The Back end lives in this Sheet
The public site has no Back end. Only people the Sheet is shared with can see it.
- **Leads** tab: every space with its rate, capacity, access, confidence, source, and what still needs checking. Use the filter buttons in the header row. To pull in the latest live data, use **Venue verify** → **Refresh Leads from the live site**.
- **Colours** tab: one row per filter bubble. Type a colour like `#F472B6`, then use **Venue verify** → **Publish colours**. It's live in about a minute.
- **Submissions** and **Links** tabs: venue verifications and invite links (see above).
