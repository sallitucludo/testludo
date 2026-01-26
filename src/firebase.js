import { initializeApp } from 'firebase/app';
import { getFirestore } from 'firebase/firestore';

const firebaseConfig = {
  apiKey: "AIzaSyCKRLXpMjIAXfLmOBxPLblPuftDxfKJP2c",
  authDomain: "comparasso-91837.firebaseapp.com",
  projectId: "comparasso-91837",
  storageBucket: "comparasso-91837.appspot.com",
  messagingSenderId: "564954347498",
  appId: "1:564954347498:web:f5c2e53b6e9e5a8d6b9e3f"
};

const app = initializeApp(firebaseConfig);
export const db = getFirestore(app);
