# Roller Fan HQ: setup

Fan HQ is your private fan dashboard. It reads the **Roller fan list** Google Sheet that rollerhq.co.uk/fans writes to, so there's nothing to import and no new company holding fan data. It runs as a Google Apps Script web app: free, and you sign in with your Google accounts.

What's in it:
The menu has seven items:
- **Home:** four big buttons (find fans in a place, build an audience, email fans, text fans), then contactable fans, new in 30 days, superfans, a growth line, a world map you can scroll to zoom (click a country or town to open those fans), countries, top cities, where fans came from (`?src=` tags), pinned audiences and suggested next steps.
- **Streaming (on Home):** your totals from Spotify, Apple Music, YouTube, Amazon Music, Deezer, TIDAL, SoundCloud and your distributor. Tap **Update numbers** and copy them in from each artist dashboard (no platform lets an outside page read them for free). Every update is kept in a **Streaming** tab, so you can see the change since last time. These are band totals only and never link to a fan.
- **Fans:** search, sort, a fan card with fan score, tags and presale codes, and CSV download.
- **Audiences:** your saved audiences (open, email or text each in one click) and **+ Build new**: one-tap starters (superfans, can be texted, near your top city, birthdays this month, new fans, has a code) or filters (city, country, near a city, source tag, sign-up date, can be texted, fan level, tag, birthday month, has a code), seen on a map or as a list, then saved and pinned.
- **Merch:** sales, fans who bought, repeat buyers, best sellers (click one to get the fans who bought it as an audience), sales by month, where buyers live and recent orders. Orders come from Shopify (step 7).
- **Live:** tickets sold, fans who came, fans who came back, every show (click one to get its ticket buyers as an audience), fans who haven't got a ticket for an upcoming show, where gig-goers live and recent ticket orders. Tickets come from your ticket site (step 8).
- **Send:** three tabs. **Email** is a newsletter builder (heading, text, image, button, divider blocks, plus templates for a new single, a show and a presale), a desktop/phone preview, saved drafts, a test send to yourselves, then a typed confirm; sending is off until step 6. **Text**: write a text, preview it, see the cost, then confirm by typing `SEND <number>`; texting stays off until step 5. **Sent**: every email and text send, who pressed the button and the cost.
- **Setup:** shows how many setup steps are left (also as a red number in the menu).

Takes about 15 minutes. Do steps 1 to 4 signed in to the **Roller Google account** (the one that owns the Sheet).

## Before you start: the sign-up script
The live sign-up script is already on the latest version (one box, mobile or email). If you ever paste in a newer one:
1. Open the Sheet, then **Extensions > Apps Script**.
2. Replace everything in `Code.gs` with the new `setup/fan-signups.gs` and press **Save**.
3. Pick **setup** in the function menu and press **Run**. This adds the new columns (Text consent, Birthday, Texts stopped, Tags, Emails stopped) to the Fans tab. Existing rows aren't touched.
4. **Deploy > Manage deployments > pencil icon > Version: New version > Deploy.** The URL stays the same.

## 1. Make the dashboard project
1. Go to https://script.google.com and press **New project**. Name it **Roller Fan HQ**.
2. Replace everything in `Code.gs` with `setup/fan-dashboard/Code.gs`.
3. Press **+** next to Files, choose **HTML**, name it `Index` (no `.html`), and paste in `setup/fan-dashboard/Index.html`.
4. Press **Save**.

## 2. Tell it which Sheet and who may open it
**Project Settings** (cog) > **Script properties** > **Add script property**:

| Property | Value |
|---|---|
| `SHEET_ID` | `1rEmxshUEAXJW4tflfYrbbcvWyqsIoJyxw5eKKzsjH2k` |
| `ALLOWED_EMAILS` | The Google emails that may open it, comma separated. If you both use the Roller account, just that one. |

If you'll each use your own Google account, also share the Sheet with both of you as **Editor** (Share button in the Sheet). Nobody else.

## 3. Run setup once
Back in the editor, pick **setup** and press **Run**. Approve the permissions (Advanced > Go to Roller Fan HQ > Allow). It adds tabs to the Sheet: Audiences, Texts sent, Text log, Presale codes, Do not contact, Email drafts, Emails sent, Merch orders and Ticket sales.

## 4. Publish it privately
1. **Deploy > New deployment**, cog > **Web app**.
2. **Execute as: User accessing the web app.** **Who has access: Anyone with Google account.**
   This sounds open, but it isn't: anyone not in `ALLOWED_EMAILS` gets a "this page is private" message and no data, and they couldn't open the Sheet anyway.
3. Press **Deploy** and bookmark the URL. Each of you opens it once and presses Allow.

When you update the code later: **Manage deployments > pencil > New version**, so the bookmark keeps working.

## 5. Texting with Twilio (when you're ready)
Texting is off until every box in the dashboard's **Setup** page is ticked.

**Costs (Twilio's UK price list, checked 11 Dec 2026):** a UK mobile number is US$2.50 a month (about £1.90), and each text is US$0.056 (about 4.5p) per 160 characters. Emoji make texts shorter, so they can cost double. 500 fans is roughly £22 a send.

1. Make a Twilio account and upgrade it (a trial can only text numbers you've verified). Add a spending limit or low-balance alert in Billing.
2. Buy a **UK mobile number** (+447...). Twilio asks for an address and ID for UK numbers. Landline (01/02) numbers can't send texts. Avoid a letter-based sender name like "ROLLER": fans can't reply STOP to those.
3. Make an **API key** (Account > API keys > Standard). Copy the SID and secret once.
4. In the **dashboard** project's Script properties add:
   - `TWILIO_ACCOUNT_SID` (starts AC)
   - `TWILIO_API_KEY` (starts SK) and `TWILIO_API_SECRET`
   - `TWILIO_FROM` = your Twilio number, e.g. `+447700900123`
   - `TEST_NUMBERS` = your own two mobiles, comma separated
5. **STOP replies:** Twilio already blocks anyone who replies STOP. To mark it in the Sheet too:
   - In the **sign-up** project's Script properties add `TWILIO_WEBHOOK_KEY` = a long random word (e.g. from a password generator). Never share it.
   - In Twilio: Phone Numbers > your number > Messaging > **A message comes in**: Webhook, HTTP POST, URL = your sign-up `/exec` URL + `?key=` + that word.
   - Text STOP to your number from your own phone and check the "Texts stopped" column fills in. Text START to undo it. If it doesn't fill in, don't worry: the dashboard also marks a fan as stopped the first time Twilio refuses to text them.
6. In the dashboard, write a text and press **Send a test to our phones**.
7. When the test arrives, add `TEXTING_ENABLED` = `yes`.

## 6. Newsletters with Brevo (when you're ready)
Newsletters go out through **Brevo**, not Gmail. Sending from Gmail through Apps Script is capped at 100 recipients a day on a normal Google account, has no proper unsubscribe handling and puts the Roller Gmail account at risk of being flagged as spam.

**Costs (Brevo's UK pricing page, checked 11 Dec 2026):** the free plan sends up to 300 emails a day with a small "Sent with Brevo" footer. Starter is £6 a month for 5,000 emails a month with no daily cap (removing the Brevo logo is £7.20 a month on top). Stay on free until the list passes about 300.

1. Sign up at brevo.com with the Roller email.
2. **Senders, domains & dedicated IPs > Domains:** add `rollerhq.co.uk` and add the DNS records Brevo shows (where you bought the domain). Gmail and Yahoo reject bulk mail "from" a gmail.com address sent by another service, so you need your own domain.
3. **Senders:** add a sender such as `hello@rollerhq.co.uk`, name "Roller". For replies to reach you, set up forwarding for that address, or set `EMAIL_REPLY_TO` to the Roller Gmail.
4. **SMTP & API > API keys:** make a key called Fan HQ.
5. In the **dashboard** project's Script properties add:
   - `BREVO_API_KEY`
   - `EMAIL_FROM` = the sender address from step 3
   - `EMAIL_FROM_NAME` = `Roller` (optional)
   - `EMAIL_REPLY_TO` (optional)
   - `TEST_EMAILS` = your own inboxes, comma separated
   - `EMAIL_DAILY_LIMIT` = `300` on the free plan. Raise it if you upgrade.
6. Build a newsletter, press **Send a test to us**, and check it on your phones.
7. When it looks right, add `EMAIL_ENABLED` = `yes`.

How a send works: Fan HQ makes a Brevo list with exactly the fans in the audience who can be emailed, creates a campaign and sends it. You'll see each one under Campaigns in Brevo, with opens and clicks. Unsubscribes happen on Brevo's page, and Fan HQ copies them into the "Emails stopped" column so those fans are left out of everything after that.

## 7. Merch buyers from Shopify (when the shop is on Shopify)
**What makes a superfan (your definition, 14 Dec 2026):** someone who buys merch, buys tickets, interacts with the band and streams the songs. Fan HQ checks each of those four. A fan is a **Superfan** with 3 or more of them, a **Fan** with at least 1. Merch and tickets come from your Shopify and Bandsintown data. "Interacts" comes from tags like interacts, replied, dm, commented, crew, vip, album-shoot or saw-live, or a fan who signed up again or found you in real life. Streaming can't be seen per fan on Spotify, so tag fans "streams" (or "presaved") when you know they do. The points score still ranks fans within each level.

Fans who buy merch score superfan points: first order +25, each repeat order +10 (up to +20), and £50 or more in total +10. Cancelled and refunded orders don't count. Orders land in a **Merch orders** tab and are matched to fans by email or mobile. Buyers who never joined the list are only counted, never added as fans or contacted.

**Quick way, no setup:** in Shopify go to **Orders > Export**, choose "All orders" and "CSV for Excel", then in Fan HQ open **Setup > Merch from Shopify > Import orders CSV**. Re-importing is safe: orders update by order number.

**Automatic daily sync:**
1. Sign in to the Shopify **Dev Dashboard** (dev.shopify.com) with the same account that owns the store, and create an app called "Roller Fan HQ". (Shopify stopped letting new stores make "custom apps" inside the admin, so this is the route now.)
2. On the app's version, give it the Admin API scopes **read_orders** and **read_customers**. If you want orders older than 60 days, add **read_all_orders** too. Release the version and install the app on your store.
3. If Shopify asks about **protected customer data**, request the name, email and phone fields with the reason "Match our own shop orders to our own fan list". If a sync runs but every order comes in with a blank email, this step is what's missing.
4. From the app's **Settings**, copy the Client ID and Client secret. In Fan HQ's **Script properties** add:
   - `SHOPIFY_STORE` = the bit before .myshopify.com (for example `roller-merch`)
   - `SHOPIFY_CLIENT_ID` and `SHOPIFY_CLIENT_SECRET`
   - optional `SHOPIFY_API_VERSION` (defaults to `2026-10`)
5. Run **setup** again. It adds a daily 6am sync. Then press **Sync now** in Fan HQ Setup.

Fan HQ swaps the Client ID and secret for a 24-hour access token each time (Shopify's client credentials grant). The app and the store must be in the same Shopify organisation. If a sync fails, the reason shows in Setup.

## 8. Gig tickets (Live)
Fans who buy tickets score superfan points: tickets for a show +20, each extra show +10 (up to +20), checked in at the door +5. Refunds don't count. Ticket orders land in a **Ticket sales** tab and match fans by email or mobile. Ticket buyers who never joined the list are only counted, never contacted.

To add a show: export its orders or attendee list as CSV from your ticket site (Dice, Skiddle, Eventbrite, Ticket Tailor, See Tickets and most others work), then **Setup > Live tickets > Import tickets CSV**. Fan HQ reads the usual column names (email, phone, name, event, quantity, total, checked in). If the file has no show name it asks you for one. Importing the same file again updates it. Check first that the ticket site's terms let you use buyers' details this way: some only share details of buyers who ticked a box to hear from the artist.

## The rules sending follows (UK PECR and GDPR)
Emails:
- Only fans who joined with their email and haven't unsubscribed. This is checked again at the moment of sending.
- Every email has an unsubscribe link, says why they're getting it and links to the privacy policy. Fan HQ won't send without the link.
- Same typed `SEND <number>` confirm as texts, and the daily limit is enforced.

Texts:
- Only fans who joined with their mobile number (pressing Join next to the text wording) and haven't replied STOP. The server checks this again at the moment of sending, whatever the audience says.
- Every text says it's from Roller and ends with "Reply STOP to opt out" (added if you leave it out).
- Nothing sends until one of you reviews it and types `SEND <number of fans>`. The confirm only works once, for 15 minutes, for the person who pressed Review.
- Between 9pm and 8am UK time it needs an extra "send anyway" tick.
- Every send is logged with who sent it (Texts sent tab) and every fan's result (Text log tab).
- Fans whose email or phone is in the **Do not contact** tab never show up anywhere in the dashboard.

## Deleting a fan (unsubscribe or data request)
Add their email or phone to the **Do not contact** tab, delete their row in **Fans**, delete their rows in **Presale codes**, delete their rows in **Merch orders** and **Ticket sales** (Shopify keeps its own order record for the shop's accounts). If they'd opted in to texts, they've usually already replied STOP, which Twilio remembers.

## Privacy policy
The policy at rollerhq.co.uk/fans/#privacy names Google (where the list and this dashboard live), Brevo (emails), Twilio (texts), Shopify (shop orders matched to fans) and your ticket sites (ticket buyers matched to fans). Fill in the ticket sites you use in the highlighted blank. If you add or change a tool, update the policy in the same change.

## Daily streaming numbers (free)

Fan HQ can pull these every morning at 7am by itself:
- **YouTube** subscribers and all-time views. In the Apps Script editor, click **Services +**, add **YouTube Data API v3**, then add a Script property `YOUTUBE_CHANNEL` with your handle (like `@rollerband`) or channel id (starts `UC`).
- **Deezer** fans. Add `DEEZER_ARTIST_ID`: the number at the end of your Deezer artist link (deezer.com/artist/**12345**).

Then run `setup()` once and click Allow. "Refresh now" on Home pulls them straight away.

Everything else stays typed in by hand. Spotify removed follower numbers from its free API in February 2026, and Apple Music, Amazon Music and TIDAL don't publish numbers at all. Paid tools such as Viberate (from €25 a month) track Spotify monthly listeners daily, but only in their own dashboard.
