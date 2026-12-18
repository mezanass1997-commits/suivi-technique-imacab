/* Configuration Firebase de l'application.
   Firebase console > Paramètres du projet (roue dentée) > Vos applications > Application Web > « Config ».
   Copie les valeurs entre les guillemets. Ces valeurs ne sont pas secrètes : la sécurité vient des règles Firestore.
   Tant que apiKey est vide, l'application propose seulement le mode démo (données sur l'appareil). */
window.SUIVI_CONFIG = {
  firebase: {
    apiKey: '',
    authDomain: '',
    projectId: '',
    storageBucket: '',
    messagingSenderId: '',
    appId: ''
  }
};
