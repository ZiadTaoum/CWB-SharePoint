import { initializeApp } from "firebase/app";
import { getFirestore } from "firebase/firestore";
import { getMessaging } from "firebase/messaging";
// import { getAnalytics } from "firebase/analytics";

const firebaseConfig = {
  apiKey: "AIzaSyDA1cHIAyIzDKp_zoNpl1tVkZZrSt7ANf0",
  authDomain: "sp-notifications-46dca.firebaseapp.com",
  projectId: "sp-notifications-46dca",
  storageBucket: "sp-notifications-46dca.appspot.com",
  messagingSenderId: "1020841661545",
  appId: "1:1020841661545:web:feef7c96c0a497d71c7ef8",
  measurementId: "G-JKNGW3HG9H"
};

// Initialize Firebase
const app = initializeApp(firebaseConfig);
const db = getFirestore(app);
const messaging = getMessaging(app);
// const analytics = getAnalytics(app); // Optional

export { db, messaging };