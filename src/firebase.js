import { initializeApp } from 'firebase/app';
import { getFirestore } from 'firebase/firestore';

const firebaseConfig = {
  apiKey: "AIzaSyCysnpV9xaNl8cxdtQ8cAmrMY6jja7VYCM",
  authDomain: "test-asso-46e78.firebaseapp.com",
  projectId: "test-asso-46e78",
  storageBucket: "test-asso-46e78.firebasestorage.app",
  messagingSenderId: "657001275578",
  appId: "1:657001275578:web:4ad5e045600965dced6283",
  measurementId: "G-ZHJR60BREG"
};

const app = initializeApp(firebaseConfig);
export const db = getFirestore(app);
