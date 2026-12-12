import { initializeApp } from 'firebase/app';
import {
  browserLocalPersistence,
  browserPopupRedirectResolver,
  GoogleAuthProvider,
  initializeAuth,
} from 'firebase/auth';
import {
  disableNetwork,
  doc,
  enableNetwork,
  getDocFromServer,
  initializeFirestore,
} from 'firebase/firestore';
import firebaseConfig from '../firebase-applet-config.json';

const app = initializeApp(firebaseConfig);

export const db = initializeFirestore(
  app,
  { experimentalForceLongPolling: true },
  firebaseConfig.firestoreDatabaseId
);
export const auth = initializeAuth(app, {
  persistence: browserLocalPersistence,
  popupRedirectResolver: browserPopupRedirectResolver,
});
export const googleProvider = new GoogleAuthProvider();

export const FIRESTORE_QUOTA_UPGRADE_URL = `https://console.firebase.google.com/project/${firebaseConfig.projectId}/firestore/databases/${firebaseConfig.firestoreDatabaseId || '-default-'}/data?openUpgradeDialog=true`;

const QUOTA_PT_DAY_STORAGE_KEY = 'transitolog_firestore_quota_pt_day_v1';

function getCurrentPacificDateKey(): string {
  try {
    return new Intl.DateTimeFormat('en-CA', {
      timeZone: 'America/Los_Angeles',
      year: 'numeric',
      month: '2-digit',
      day: '2-digit',
    }).format(new Date());
  } catch {
    return new Date().toISOString().slice(0, 10);
  }
}

function readStoredQuotaFlag(): boolean {
  if (typeof window === 'undefined' || !window.localStorage) return false;
  try {
    const storedDay = window.localStorage.getItem(QUOTA_PT_DAY_STORAGE_KEY);
    if (!storedDay) return false;
    if (storedDay === getCurrentPacificDateKey()) return true;
    window.localStorage.removeItem(QUOTA_PT_DAY_STORAGE_KEY);
    return false;
  } catch {
    return false;
  }
}

let quotaExceededFlag = readStoredQuotaFlag();
let quotaLoggedOnce = false;
const quotaListeners = new Set<() => void>();

if (quotaExceededFlag) {
  void disableNetwork(db).catch(() => {});
}

export function isQuotaExceededError(error: unknown): boolean {
  const msg = error instanceof Error ? error.message : String(error ?? '');
  const code =
    typeof error === 'object' && error !== null && 'code' in error
      ? String((error as { code?: unknown }).code ?? '')
      : '';
  return (
    code === 'resource-exhausted' ||
    /resource-exhausted|quota limit exceeded|quota exceeded/i.test(msg)
  );
}

export function isFirestoreQuotaExceeded(): boolean {
  return quotaExceededFlag;
}

export function markFirestoreQuotaExceeded(): void {
  if (!quotaExceededFlag) {
    quotaExceededFlag = true;
    try {
      if (typeof window !== 'undefined' && window.localStorage) {
        window.localStorage.setItem(QUOTA_PT_DAY_STORAGE_KEY, getCurrentPacificDateKey());
      }
    } catch {
      // ignore storage errors
    }
    // Immediately halt Firestore SDK background write retries / exponential backoff spam
    void disableNetwork(db).catch(() => {});
    for (const listener of quotaListeners) {
      try {
        listener();
      } catch {
        // ignore
      }
    }
  }
}

export function resetFirestoreQuotaExceeded(): void {
  quotaExceededFlag = false;
  try {
    if (typeof window !== 'undefined' && window.localStorage) {
      window.localStorage.removeItem(QUOTA_PT_DAY_STORAGE_KEY);
    }
  } catch {
    // ignore
  }
  void enableNetwork(db).catch(() => {});
  for (const listener of quotaListeners) {
    try {
      listener();
    } catch {
      // ignore
    }
  }
}

export function subscribeQuotaExceeded(listener: () => void): () => void {
  quotaListeners.add(listener);
  return () => {
    quotaListeners.delete(listener);
  };
}

export enum OperationType {
  CREATE = 'create',
  UPDATE = 'update',
  DELETE = 'delete',
  LIST = 'list',
  GET = 'get',
  WRITE = 'write',
}

export interface FirestoreErrorInfo {
  error: string;
  operationType: OperationType;
  path: string | null;
  authInfo: {
    userId?: string | null;
    email?: string | null;
    emailVerified?: boolean | null;
    isAnonymous?: boolean | null;
    tenantId?: string | null;
    providerInfo?: {
      providerId?: string | null;
      email?: string | null;
    }[];
  };
}

export function handleFirestoreError(
  error: unknown,
  operationType: OperationType,
  path: string | null
): never {
  const isQuota = isQuotaExceededError(error);
  if (isQuota) {
    markFirestoreQuotaExceeded();
  }

  const errInfo: FirestoreErrorInfo = {
    error: error instanceof Error ? error.message : String(error),
    authInfo: {
      userId: auth.currentUser?.uid,
      email: auth.currentUser?.email,
      emailVerified: auth.currentUser?.emailVerified,
      isAnonymous: auth.currentUser?.isAnonymous,
      tenantId: auth.currentUser?.tenantId,
      providerInfo:
        auth.currentUser?.providerData?.map((provider) => ({
          providerId: provider.providerId,
          email: provider.email,
        })) || [],
    },
    operationType,
    path,
  };

  if (!isQuota || !quotaLoggedOnce) {
    if (isQuota) quotaLoggedOnce = true;
    console.error('Firestore Error: ', JSON.stringify(errInfo));
  }
  throw new Error(JSON.stringify(errInfo));
}

async function testConnection() {
  if (quotaExceededFlag) return;
  try {
    await getDocFromServer(doc(db, 'test', 'connection'));
  } catch (error) {
    if (isQuotaExceededError(error)) {
      markFirestoreQuotaExceeded();
      return;
    }
    // Silently handle offline/network failures so the panel operates normally
    // without logging a red configuration error to the console.
  }
}

void testConnection();
