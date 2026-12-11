# Roller City

A top-down pixel-art city that works as Roller's link in bio. Fans skate into the Club, Shop, Studio, Cinema, Vinyl Shop, Pre-Save Stage and Box Office.

Live: https://musicbyroller.github.io/Roller-city/

## Files
- `index.html` is the whole game (one file, no build step).
- `outro.mp3` is the album outro, no longer used in the street.
- `studio.mp3` plays inside the studio and, muffled, outside the studio door.
- `cinema.mp3` is the looping cinema ambience, played inside the cinema only.
- `presave.mp3` is a ~46s loop that plays near the Pre-Save Stage, and also inside the club (muffled outside it).
- `crowd.mp3` is a crowd cheer loop heard only at the Pre-Save Stage.
- `og.png` is the share preview image for links.
- `vinyl.mp3` is a ~30s loop that plays near the Vinyl Shop.
- `beep.mp3` is a scanner beep that loops near the Shop door.
- `street.mp3` is the city ambience.
- `fans/` is the fan sign-up page at https://rollerhq.co.uk/fans/ (form, own privacy policy, hero photo, self-hosted fonts). Sign-ups go to a Google Sheet: see `setup/FAN-SIGNUPS.md`. Paste the Apps Script web app URL into `sheetUrl` in `fans/index.html` to switch it on.
- `setup/` holds the Google Apps Script for sign-ups and its setup steps. Nothing secret.
- `setup/fan-dashboard/` is Roller Fan HQ, the private fan dashboard (audiences, map, presale codes, newsletters via Brevo, texting via Twilio). It runs in Google Apps Script, not on this site: see `setup/fan-dashboard/SETUP.md`.
- `_config.yml` keeps `setup/` off the public website. The files stay here on GitHub.

## Updating links
The "Join the list" buttons go to `/fans/` (the `join` link). If you later use Laylo instead, put its link in `laylo` and the buttons switch to it.

Open `index.html` and edit the `CONFIG` block near the top of the script: `spotify`, `shop`, `vinyl`, `presave`, `instagram`, and the `tracks` list. Empty links show a "soon" button.

## Before sharing widely
- Check Jackson and MATTII are both happy for the audio files and song titles to be public.
- Replace `street.mp3` with your own recording or a licensed clip.
- Have a music lawyer review any label, publishing or sync deal before signing.


## Custom domain
The site is served at https://rollerhq.co.uk (GoDaddy DNS to GitHub Pages). The `CNAME` file in this repo must stay in place.
