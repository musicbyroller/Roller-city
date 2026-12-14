# Fan sign-ups: Google Sheet setup

The page at https://rollerhq.co.uk/fans/ sends each sign-up to a private Google Sheet in Roller's Google account, through a small Google Apps Script. It's free. This takes about 10 minutes and has to be done by whoever owns the Roller Google account, because Google asks that person to approve it.

## 1. Make the Sheet
1. Signed in to the Roller Google account, go to https://sheets.new
2. Name it **Roller fan list**. Don't share it with anyone you don't need to.

## 2. Add the script
1. In the Sheet: **Extensions > Apps Script**.
2. Delete what's in `Code.gs` and paste in the whole of `setup/fan-signups.gs` from this repo.
3. Press **Save** (the disk icon).
4. In the function menu at the top, pick **setup** and press **Run**.
5. Google asks for permission. Choose the Roller account. You'll see "Google hasn't verified this app": that's normal for your own script. Press **Advanced**, then **Go to (project name)**, then **Allow**. It only asks for access to this one spreadsheet.
6. Back in the Sheet you should now have a tab called **Fans** with headings.

## 3. Publish it as a web app
1. In Apps Script: **Deploy > New deployment**.
2. Click the cog next to "Select type" and pick **Web app**.
3. Description: `Roller fan sign-ups`. **Execute as: Me**. **Who has access: Anyone**.
   ("Anyone" only means the form can post to it without signing in. Nobody can read the Sheet through it.)
4. Press **Deploy** and copy the **Web app URL**. It ends in `/exec`.

## 4. Switch the page on
Send that URL to Claude (or edit it yourself): in `fans/index.html`, paste it into `sheetUrl: ""` near the bottom of the file. Once that's merged into `main`, the form is live.

## 5. Test it
Open https://rollerhq.co.uk/fans/ on your phone, sign up with your own email, and check a new row appears in the **Fans** tab. Sign up again with the same email: it should update that row, not add a second.

## Good to know
- Fans sign up with a mobile number OR an email (their choice), and can add their name. Each row records which one they gave and the exact wording they agreed to.
- If you replace the script with a newer version from this repo, run **setup** once more (it only rewrites the heading row) and then publish a new version as below.
- The private fan dashboard (Roller Fan HQ) reads this same Sheet: see `setup/fan-dashboard/SETUP.md`.
- If you change the script later, use **Deploy > Manage deployments > Edit (pencil) > Version: New version**, so the URL stays the same.
- Tagged links: add `?src=` to links so you can see what works, e.g. `rollerhq.co.uk/fans/?src=instagram` or `?src=hoxton-poster`. It lands in the **Source** column.
- Deleting someone (unsubscribe or a data request): delete their row. Keep a note of the email in a separate "Do not contact" tab so they aren't re-added by mistake.
- The privacy policy at `/fans/#privacy` names Google as where the list and the dashboard live, Brevo for emails and Twilio for texts. If you move the list somewhere else (Laylo, Mailchimp) or change tools, update that policy in the same change.
