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
