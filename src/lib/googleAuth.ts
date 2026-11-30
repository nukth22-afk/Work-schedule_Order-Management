import { initializeApp, getApps, FirebaseApp } from 'firebase/app';
import {
  getAuth,
  signInWithPopup,
  GoogleAuthProvider,
  onAuthStateChanged,
  Auth,
  User,
} from 'firebase/auth';
import firebaseConfig from '../../firebase-applet-config.json';

export const SCOPES = ['https://www.googleapis.com/auth/spreadsheets'];

let authInstance: Auth | null = null;

function getSafeAuth(): Auth | null {
  if (authInstance) return authInstance;
  try {
    const app: FirebaseApp =
      getApps().length > 0 ? getApps()[0] : initializeApp(firebaseConfig);
    authInstance = getAuth(app);
    return authInstance;
  } catch {
    return null;
  }
}

const createGoogleProvider = () => {
  const provider = new GoogleAuthProvider();
  SCOPES.forEach((scope) => provider.addScope(scope));
  provider.setCustomParameters({
    prompt: 'consent select_account',
    include_granted_scopes: 'true',
  });
  return provider;
};

let isSigningIn = false;
// Strictly in-memory OAuth access token cache (never stored in localStorage/sessionStorage)
let cachedAccessToken: string | null = null;

async function hasSheetsScope(accessToken: string): Promise<boolean> {
  try {
    const res = await fetch(
      `https://www.googleapis.com/oauth2/v3/tokeninfo?access_token=${encodeURIComponent(
        accessToken
      )}`
    );
    if (!res.ok) return true;
    const info = (await res.json()) as { scope?: string };
    const granted = (info.scope ?? '').split(/\s+/);
    return granted.includes('https://www.googleapis.com/auth/spreadsheets');
  } catch {
    return true;
  }
}

export const initAuth = (
  onAuthSuccess?: (user: User, token: string) => void,
  onAuthFailure?: () => void
) => {
  const auth = getSafeAuth();
  if (!auth) {
    onAuthFailure?.();
    return () => {};
  }
  return onAuthStateChanged(auth, (user: User | null) => {
    if (user) {
      if (cachedAccessToken) {
        onAuthSuccess?.(user, cachedAccessToken);
      } else if (!isSigningIn) {
        cachedAccessToken = null;
        onAuthFailure?.();
      }
    } else {
      cachedAccessToken = null;
      onAuthFailure?.();
    }
  });
};

export const googleSignIn = async (): Promise<{
  user: User;
  accessToken: string;
} | null> => {
  const auth = getSafeAuth();
  if (!auth) {
    throw new Error('ระบบลงชื่อเข้าใช้ Google ไม่พร้อมใช้งานบนโดเมนนี้ กรุณาใช้โหมด Apps Script แทน');
  }

  try {
    isSigningIn = true;
    const provider = createGoogleProvider();
    const result = await signInWithPopup(auth, provider);
    const credential = GoogleAuthProvider.credentialFromResult(result);
    if (!credential?.accessToken) {
      throw new Error('ไม่สามารถรับสิทธิ์เข้าถึง Google Sheets ได้ กรุณาลองใหม่อีกครั้ง');
    }

    const granted = await hasSheetsScope(credential.accessToken);
    if (!granted) {
      cachedAccessToken = null;
      await auth.signOut();
      throw new Error(
        'ยังไม่ได้อนุญาตสิทธิ์เข้าถึง Google Sheets กรุณากดลงชื่อเข้าใช้อีกครั้งแล้วติ๊กถูก (✓) ที่ช่องสิทธิ์ Google Sheets ในหน้าต่างของ Google'
      );
    }

    cachedAccessToken = credential.accessToken;
    return { user: result.user, accessToken: cachedAccessToken };
  } finally {
    isSigningIn = false;
  }
};

export const getAccessToken = (): string | null => cachedAccessToken;

export const logout = async (): Promise<void> => {
  const auth = getSafeAuth();
  if (auth) {
    await auth.signOut();
  }
  cachedAccessToken = null;
};
