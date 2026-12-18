/* Firebase pieces used by the app, exposed as window.FB.
   Rebuild vendor/firebase.js with: cd tools && npm install && npm run build:firebase */
import { initializeApp, deleteApp } from 'firebase/app';
import {
  getAuth, initializeAuth, browserLocalPersistence, inMemoryPersistence, onAuthStateChanged,
  indexedDBLocalPersistence, browserSessionPersistence, setPersistence,
  signInWithEmailAndPassword, createUserWithEmailAndPassword, signOut, updatePassword,
  reauthenticateWithCredential, EmailAuthProvider, connectAuthEmulator
} from 'firebase/auth';
import {
  initializeFirestore, persistentLocalCache, persistentMultipleTabManager, memoryLocalCache,
  doc, collection, getDoc, getDocFromServer, setDoc, updateDoc, deleteDoc, writeBatch, onSnapshot,
  FieldPath, deleteField, serverTimestamp, connectFirestoreEmulator, waitForPendingWrites
} from 'firebase/firestore';

window.FB = {
  initializeApp, deleteApp,
  getAuth, initializeAuth, browserLocalPersistence, inMemoryPersistence, onAuthStateChanged,
  indexedDBLocalPersistence, browserSessionPersistence, setPersistence,
  signInWithEmailAndPassword, createUserWithEmailAndPassword, signOut, updatePassword,
  reauthenticateWithCredential, EmailAuthProvider, connectAuthEmulator,
  initializeFirestore, persistentLocalCache, persistentMultipleTabManager, memoryLocalCache,
  doc, collection, getDoc, getDocFromServer, setDoc, updateDoc, deleteDoc, writeBatch, onSnapshot,
  FieldPath, deleteField, serverTimestamp, connectFirestoreEmulator, waitForPendingWrites
};
