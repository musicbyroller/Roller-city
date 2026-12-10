# Roller City

A top-down pixel-art city that works as Roller's link in bio. Fans skate into the Club, Shop, Studio, Cinema, Vinyl Shop, Pre-Save Stage and Box Office.

Live: https://musicbyroller.github.io/Roller-city/

## Files
- `index.html` is the whole game (one file, no build step).
- `outro.mp3` plays quietly in the street and louder near the club.
- `studio.mp3` plays inside the studio only (the street sounds are muted in there).
- `cinema.mp3` is the looping cinema ambience, played inside the cinema only.
- `presave.mp3` is a ~46s loop that plays near the Pre-Save Stage and Dance Floor.
- `vinyl.mp3` is a ~30s loop that plays near the Vinyl Shop.
- `beep.mp3` is a scanner beep that loops near the Shop door.
- `street.mp3` is the city ambience.

## Updating links
Open `index.html` and edit the `CONFIG` block near the top of the script: `spotify`, `shop`, `vinyl`, `presave`, `instagram`, and the `tracks` list. Empty links show a "soon" button.

## Before sharing widely
- Check Jackson and MATTII are both happy for the audio files and song titles to be public.
- Replace `street.mp3` with your own recording or a licensed clip.
- Have a music lawyer review any label, publishing or sync deal before signing.


## Custom domain
The site is served at https://rollerhq.co.uk (GoDaddy DNS to GitHub Pages). The `CNAME` file in this repo must stay in place.
