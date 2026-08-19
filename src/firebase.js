import { initializeApp } from "firebase/app";
import { getFirestore } from "firebase/firestore";
import { getAuth, signInAnonymously, onAuthStateChanged } from "firebase/auth";

// ─────────────────────────────────────────────────────────────────────────
// PASTE YOUR OWN FIREBASE CONFIG HERE.
// You'll get this block from: Firebase Console → Project settings →
// "Your apps" → the web app (</>) → SDK setup and configuration.
// It is safe for this to be visible in your deployed site's code — Firebase
// projects are secured by Firestore Security Rules, not by hiding this.
// ─────────────────────────────────────────────────────────────────────────
const firebaseConfig = {
  apiKey: "AIzaSyCINLrJKlf2tQnEJ3KSTTQduVn2CXbV9AY",
  authDomain: "elht-omfs-on-call-app.firebaseapp.com",
  projectId: "elht-omfs-on-call-app",
  storageBucket: "elht-omfs-on-call-app.firebasestorage.app",
  messagingSenderId: "573484512508",
  appId: "1:573484512508:web:64126c04ab146354f65379",
};

export const isConfigured = !String(firebaseConfig.apiKey).includes("PASTE_YOUR");

const app = initializeApp(firebaseConfig);
export const db = getFirestore(app);
const auth = getAuth(app);

// The app signs in anonymously (no email/password) purely so Firestore's
// security rules can check "is this a real app session" before allowing
// reads/writes. This is separate from the app's own username/password
// accounts, which are stored as plain Firestore documents.
export const authReady = new Promise((resolve) => {
  const unsub = onAuthStateChanged(auth, (user) => {
    if (user) {
      unsub();
      resolve(user);
    } else {
      signInAnonymously(auth).catch((err) => {
        console.error("Anonymous sign-in failed:", err);
      });
    }
  });
});
