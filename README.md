# ELHT OMFS On-Call App

A department app for East Lancashire Hospitals NHS Trust OMFS — handbook, updates (guidelines/SOPs),
team chat, weekly rota with an automatic on-call summary, and DCT teaching — built to run entirely
outside Claude.ai on free hosting.

## One-time setup (do this before your first deploy)

1. **Create a Firebase project** at https://console.firebase.google.com — free, no card needed.
2. In the project, click **Build → Firestore Database → Create database** (start in production mode).
3. Go to **Build → Authentication → Sign-in method** and enable **Anonymous**.
4. Go to **Project settings → General → Your apps**, click the web icon (`</>`), register an app
   (no need for Firebase Hosting here), and copy the `firebaseConfig` object it shows you.
5. Open `src/firebase.js` in this project and paste your values in over the `PASTE_YOUR_...`
   placeholders.
6. In the Firebase console, go to **Firestore Database → Rules**, paste in the contents of
   `firestore.rules` from this project, and click **Publish**.

## Deploying

1. Create a free GitHub account (https://github.com) and a free Netlify account
   (https://netlify.com) if you don't already have them.
2. Push/upload this whole folder to a new GitHub repository.
3. In Netlify: **Add new site → Import an existing project → Deploy with GitHub**, pick the
   repository. Netlify reads `netlify.toml` in this project automatically, so build settings
   don't need to be entered by hand.
4. Netlify gives you a live `https://something.netlify.app` link once the first build finishes
   (usually 1–2 minutes).

## First launch

Open your new Netlify link **yourself, first**, before sharing it with anyone. The very first
visit shows a "set up the app" screen — whoever completes it becomes the founding admin.
After that, share the link with the department; everyone else will see a login/request screen.

## Making changes later

Edit files in this project (or ask Claude to), then push the changes to the same GitHub
repository — Netlify redeploys automatically within a minute or two. Everyone's accounts, chat,
notices and rota live in Firestore, completely separate from the website files, so redeploying
never touches that data.

## A few honest limits

- Passwords are hashed but this is not bank-grade security — keep patient-identifiable
  information out of every part of this app, including chat.
- Firestore Security Rules only check that a visitor's browser has run the app (via anonymous
  sign-in) — they don't enforce who's an admin. All real control happens inside the app's own
  logic.
- The free tiers of Firebase and Netlify are generous for a department of a few dozen people,
  but their exact terms can change — check firebase.google.com/pricing and netlify.com/pricing
  if this ever grows a lot.

## Interface update — "Clinical Pulse" (August 2026)

The interface now follows the Clinical Pulse design system (the Stitch design), while the app's
behaviour, data and Firebase setup are unchanged. What moved:

- **Design tokens.** Colours, type and spacing come from `tailwind.config.js` and the CSS
  variables at the top of `src/index.css`. Change a colour once there and it changes everywhere.
- **Type.** Hanken Grotesk for everything, JetBrains Mono for small caps labels, times and codes
  (loaded from Google Fonts in `index.html`).
- **Dark mode.** A sun/moon toggle in the header; the choice is remembered. It works by putting a
  `dark` class on `<html>`, which flips the variables in `src/index.css`.
- **Navigation.** Five tabs: Home · Rota · Handbook · Teaching · Board. Teaching is now a tab of its
  own rather than a page opened from Home. Admin stays behind the shield icon in the header.
- **Board.** The old Chat and Updates tabs are one "Noticeboard" tab with a Chat / Updates switch.
  A floating button in the bottom-right jumps straight to it, with a red dot when there is
  something new since you last looked.
- **Home.** The on-call panel is now a hero card with a blue accent bar and a pulsing
  "On call now" pill.
- **Rota.** Day sections carry a blue accent edge.

## v2.6 — profiles, open swaps, rota order fix

- **Rota now picks the week by its dates, not by upload order.** The on-call box used to read
  whichever rota was uploaded most recently, so uploading next week's sheet blanked today's
  on-call. It now finds the uploaded rota whose own dates contain today (preferring one with its
  on-call rows mapped), falls back to the next rota that starts after today, and only then to the
  most recent finished one. Weeks can be uploaded in any order, as far ahead as you like. The Rota
  tab also opens on the week covering today, lists the week chips in date order with a
  "This week ·" marker, and shows each sheet's date range instead of its upload time.
- **Your profile.** Tap your avatar (or the department name) in the header to open it: name, grade,
  designation, a short intro, and either an uploaded photo or an initials avatar in one of five
  tints. Photos are cropped square and stored at 192px (~10 KB) on your own user record, so they
  appear for everyone — in the header, the direct-message list and message threads. Username can
  be changed too (it's your login; earlier messages keep the old one, and the screen says so).
- **Open swap requests.** A request can now go to the whole department instead of one person:
  post the shift you need covered or swapped and anyone free can offer to take it. The first offer
  goes back to you to confirm, then to an admin to approve, then it's visible to everyone —
  declining an offer puts it back on the open board for someone else. Every screen carries the
  reminder that this is not a substitute for the official email to the rota team or your manager,
  and the admin approval step now says plainly that the rota sheet needs updating once a swap is
  agreed.

## v2.5 — night guide, audits, private messages

- **Night SHO page is populated.** The Abscess & Infection quick handbook is now built in as six
  tiles — Ludwig's angina, Submandibular space, Dental abscess, Periorbital & orbital, a
  one-minute on-call guide, and About this guide — with the source's own bullets, tables and
  red/amber warning boxes. Admins can edit any section in plain text, hide one, or restore the
  original (edits are stored per section in `nightsSections`, so the built-in text is never lost).
  Admins can still add their own tiles and upload PDFs to the page.
- **Audits.** A new Audits tile on Home opens a page with:
  - a **meeting tile** — the next audit & M&M meeting with its date, time and venue, maintained by
    admins (`meta/auditMeeting`);
  - a **joining tile** — the Teams link when an admin adds it, plus the meeting agenda PDF
    (uploaded, up to 15 MB, or a link);
  - the **audit programmes** — title, everyone doing it, and a status of On going / Submitted for
    approval / Completed. Any member can add a programme; it is visible only to them until an admin
    approves it, and admins see a badge on the Home tile while anything is waiting. Whoever added a
    programme (and any admin) can change its status, edit it or delete it.
- **Private messages.** The Board now has three views: Team, Direct and Updates. Direct is a
  WhatsApp-style list of colleagues, one thread each. A message is stored with both usernames and
  the app only ever loads threads that include you, so nothing private appears in the team chat.
  Unread counts sit next to each name and on the Direct tab. You can delete your own messages.
  Note the database rules are still trust-based (any signed-in member of the app), so this is
  private by design, not encrypted — keep patient-identifiable details out, as everywhere else.
- **Key numbers are editable.** Admins get a pencil on the Key numbers card on Home — add, edit,
  reorder-by-retyping or delete entries, or restore the built-in list. Saved in `meta/keyNumbers`
  and live for everyone.
- **Swap history can be cleared.** Admins get "Delete from history" on any finished swap request,
  and a "Clear history" button in the Department view that removes all finished requests at once.
  Pending requests are never deleted this way.
- **Rota Export button removed.**

## v2.4 — on-call swap requests

An "On-call swaps" tile on Home (first in the quick links, with a red badge when something needs
you). A swap passes two gates before anyone else sees it:

1. **The requester** picks who to swap with, which shift they want covered and the date, and
   optionally the shift they'll take in exchange — leave that off and it's a cover request rather
   than a straight swap. A note can be added for the admin.
2. **The other doctor** gets the request under "Needs you" and either agrees or declines.
3. **An admin** then approves or declines. Approving publishes it to the whole department; the panel
   reminds the admin that the rota sheet and the NHS system still need updating by hand, and there's
   a "Mark the rota sheet as updated" button so the team can see it has been done.

Everyone involved keeps the full history — requested, agreed, approved, declined or withdrawn —
under "My swaps". The "Department" view shows approved swaps only. Requesters can withdraw a request
while it is still pending. If browser alerts are on, a swap that needs your attention notifies you
the same way chat does.

## v2.3 — handbook tiles, admin editing, Night SHO page

- **Handbook is tiles, not dropdowns.** The first screen is a grid of topics — Bleeps & handover,
  Dental abscess, Trauma, Eyes & orbit, Children, Around the hospital, Clinics/theatres/ward rounds,
  Admissions & discharges, Booking & requests, Cerner notes & lists, Contacts. Tap one and you get
  that topic's sections in full, with a row of chips to jump between subheadings. Search still looks
  across everything.
- **Admins can edit the handbook.** Every section has Edit, which opens its text in a plain-text
  editor (`## subheading`, `- bullet`, `1. step`, `Label :: value`, `! warning`, `!! critical`) —
  no code needed. "Undo edits" puts a section back to the original text; Remove hides it. "Add a
  section" creates a new one, and typing a tile name that doesn't exist yet (e.g. Oncology) creates
  that tile.
- **PDFs work properly now.** Files are stored in chunks, so a whole handbook PDF up to 15 MB
  uploads without needing Firebase Storage. Attach documents to any section, to the handbook as a
  whole, or to a teaching session's pre-reading. Links work too.
- **Night SHO page replaces the Teaching tab in the bottom bar.** Same tiles-and-sections layout as
  the handbook, entirely admin-managed and empty until you fill it — upload the Night SHO handbook
  PDF and add sections, and a tile appears for each topic you name. Teaching hasn't gone: it opens
  from the Teaching tile on Home.
- **Bottom bar order** is now Home · Handbook · Nights · Board · Rota.

## v2.1 — rota recognition, teaching attendance, pre-reading

- **Rota dates typed as text are now recognised.** The department sheet writes dates as
  `17.08.2026`, which Excel stores as plain text, so the old code found no dates row and fell back
  to showing the sheet as a table (which is why Home never populated). The app now reads
  `17.08.2026`, `17/08/26`, `17-08-2026`, `17 Aug 2026`, `Aug 17 2026`, an optional weekday prefix,
  and real Excel dates. Day-first, as written in the UK.
- **On-call rows carry over between weeks.** Because each week's sheet has the same shape, uploading
  a new rota copies the previous rota's on-call row mapping, matched on the row's own label
  (e.g. "1st On Call (7.30-17.00)") rather than its position — so a new week syncs with no set-up.
  If the labels change, set the rows once more and the next week follows again.
- **Teaching attendance.** Each session has an "I attended" button; your own record shows at the top
  of the Teaching tab as "attended X of Y sessions held". Admins can expand that card to see a
  count per person, and tap the attended count on any session to see who marked it.
- **Pre-teaching reading, per topic.** Admins can attach links (Trust policies, NICE guidance,
  SharePoint) and files to any session. Files are stored in Firestore, so keep them under about
  700 KB — anything larger should be a link. If you want to attach large PDFs directly, enable
  Firebase Storage and we can switch the uploader over.
- The Admin tab shows the interface version ("Clinical Pulse · v2.1"), so it is easy to tell which
  build is actually live after a deploy.
