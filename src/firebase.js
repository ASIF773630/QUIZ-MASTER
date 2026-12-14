
import { initializeApp } from "firebase/app";
import { getFirestore } from "firebase/firestore";
import { getAuth } from "firebase/auth";

const firebaseConfig = {
  apiKey: "AIzaSyB855CsqQIOHnPAoj52lPcA2XZm1DBOfds",
  authDomain: "new-prototype-8zy79.firebaseapp.com",
  projectId: "new-prototype-8zy79",
  storageBucket: "new-prototype-8zy79.firebasestorage.app",
  messagingSenderId: "816814020945",
  appId: "1:816814020945:web:ec46b8c6d52859a8921b70"
};

const app = initializeApp(firebaseConfig);

export const db = getFirestore(app);
export const auth = getAuth(app);
