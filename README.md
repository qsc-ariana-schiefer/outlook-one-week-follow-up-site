# Schedule One Week Follow Up: hosted files

This repo holds only the files that Outlook loads for the **Schedule One Week Follow Up** add-in. GitHub Pages serves them at <https://qsc-ariana-schiefer.github.io/outlook-one-week-follow-up-site/>.

The add-in puts a button on an open meeting in Outlook. Clicking it opens a copy of the meeting, with the same subject, attendees, location, and notes, at the same time one week later, ready to review and send.

- `commands.html` / `commands.js`: the button's code. It runs inside Outlook, and no meeting data is sent to or stored on this site.
- `assets/`: the ribbon icons.
- `index.html`: a short description page.

**Don't edit files here.** This repo is published automatically from a private source repo (with `npm run deploy`), and the next publish overwrites any changes made here.
