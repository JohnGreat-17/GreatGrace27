# Ivie & John · #GreatGrace

This is your wedding website. Everything lives in two places:

- `index.html` holds all the words, dates, venues and settings.
- `img/` holds the photos and the proposal video.

The live site is **https://greatgrace.netlify.app**. Any change you save here goes live in about a minute.

---

## Making a change (no coding needed)

1. Open `index.html` on GitHub and click the pencil icon (top right of the file).
2. Press **Ctrl+F** (or **Cmd+F** on a Mac) and search for the words you want to change.
3. Change the words between the quote marks. Leave the quote marks, commas and brackets exactly where they are.
4. Scroll down and click **Commit changes**.
5. Wait a minute, then refresh the website.

If something breaks, open the file's **History**, find the last version that worked, and restore it. Nothing is ever lost.

---

## Where things are

Search `index.html` for the text in the middle column.

| To change… | Search for | Notes |
|---|---|---|
| Your love story | `How it began` | Replace the line that says the story is on its way. |
| Gift details | `Gift details coming soon` | Replace that line with your details. Anything here is public, so think carefully before adding bank details. |
| Dates, times, venues, map pins | `const EV=` | One line each for the traditional wedding, church and reception. |
| Colours of the day | `Dusty Rose` | Colour names and their swatch codes (like `#cdaab0`). |
| RSVP contacts | `const CON=` | Name, WhatsApp number (no + or spaces), and the number as guests see it. |
| Questions and answers | `const QS=` | Each question and answer is a pair in square brackets. |
| Gallery photos | `const PICS=` | Photo file name (without `.jpg`) and a short description. |
| Polaroid stack in "Our story" | `const STACK=` | Photo file name and the caption under it. |
| Countdown | `at:Date.UTC` | Counts down to the first event the guest is invited to. |

---

## Adding or swapping a photo

1. Make the photo a JPG, ideally under 400 KB (WhatsApp-compressed photos are usually fine).
2. In the `img` folder, click **Add file → Upload files** and upload it. Use a simple name with no spaces, like `beach-sunset.jpg`.
3. Add that name (without `.jpg`) to `const PICS=` in `index.html`.

---

## The three guest links

Each invitation group gets its own link. The link decides which events a guest sees.

| Group | Link |
|---|---|
| Traditional wedding, church and reception | `https://greatgrace.netlify.app/#gg-ivory` |
| Traditional wedding and church | `https://greatgrace.netlify.app/#gg-mauve` |
| Church only | `https://greatgrace.netlify.app` |

These links keep things tidy, but they aren't private. Anyone forwarded a full-weekend link will see every event.

---

## Reading your RSVPs

Every reply sent from the website lands in Netlify, not in anyone's WhatsApp.

1. Log in to Netlify and open the **greatgrace** project.
2. Go to **Forms**, then **rsvp**.
3. Each reply shows the guest's name, phone (if they gave one), their answer, the events they'll attend, which guest link they used, and any note.
4. To get a spreadsheet, use **Download as CSV**.

To get an email for every new RSVP, open the form's notification settings in Netlify and add an email notification for the `rsvp` form.

Guests can still reply to Jeremy, Favour or Odun on WhatsApp. Those replies won't show up in Netlify, so add them to your count by hand.
