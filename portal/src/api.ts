/** The only browser boundary for Apps Script RPCs in the React candidate. */
export interface ServerResult {
  ok: boolean;
  msg?: string;
  signedOut?: boolean;
  [key: string]: unknown;
}

export interface PortalLoadResult extends ServerResult {
  me?: { email: string; first: string; name?: string };
  member?: Record<string, unknown>;
  lead?: unknown[];
  admin?: Record<string, unknown>;
  ranks?: unknown[];
}

export interface Reward {
  id: string;
  name: string;
  cost: number;
  details: string;
}

export interface RewardState {
  earned: number;
  available: number;
  rewards: Reward[];
  requests: { id: string; name: string; cost: number; status: string; note: string }[];
}

export interface RewardResult extends ServerResult { state?: RewardState }

export interface RpcContract {
  webStart: { args: [email: string, purpose: string]; result: ServerResult };
  webCheckCode: { args: [email: string, code: string]; result: ServerResult };
  webSetPassword: { args: [ticket: string, password: string, remember: boolean]; result: ServerResult };
  webPasswordSignIn: { args: [email: string, password: string, remember: boolean]; result: ServerResult };
  webChangePassword: { args: [token: string, oldPassword: string, newPassword: string]; result: ServerResult };
  webSignOut: { args: [token: string]; result: ServerResult };
  webSignOutAll: { args: [token: string]; result: ServerResult };
  webJoinSchools: { args: []; result: ServerResult };
  webJoinRequest: { args: [email: string, name: string, school: string, note: string, details: Record<string, unknown>]; result: ServerResult };
  webJoinStatus: { args: [email: string]; result: ServerResult };
  webLoad: { args: [token: string, fresh: boolean]; result: PortalLoadResult };
  webAdminPage: { args: [token: string, page: string]; result: ServerResult };
  webAdminAction: { args: [token: string, action: string, payload: unknown]; result: ServerResult };
  webJoinHistory: { args: [token: string, kind: string, offset: number]; result: ServerResult };
  webViewAs: { args: [token: string, role: string, key: string]; result: ServerResult };
  webLeadAction: { args: [token: string, action: string, payload: unknown]; result: ServerResult };
  webRewards: { args: [token: string]; result: RewardResult };
  webRewardRequest: { args: [token: string, rewardId: string | number]; result: RewardResult };
  webPostcards: { args: [token: string, asEmail: string]; result: ServerResult };
  webPostcardImage: { args: [token: string, index: number, asEmail: string]; result: ServerResult };
  webLogos: { args: [token: string]; result: ServerResult };
  webDailyStart: { args: [token: string, request?: Record<string, unknown>]; result: ServerResult };
  webDailyPick: { args: [token: string, request: Record<string, unknown>]; result: ServerResult };
  webDailyNext: { args: [token: string, request: Record<string, unknown>]; result: ServerResult };
  webDailyMatch: { args: [token: string, request: Record<string, unknown>]; result: ServerResult };
  webDailyFinish: { args: [token: string, request: Record<string, unknown>]; result: ServerResult };
  webDailyTest: { args: [token: string, operation: string, request: Record<string, unknown>]; result: ServerResult };
  webSubmitCheckin: { args: [token: string, answers: Record<string, unknown>]; result: ServerResult };
}

export type RpcName = keyof RpcContract;
export const RPC_NAMES: readonly RpcName[] = [
  'webStart', 'webCheckCode', 'webSetPassword', 'webPasswordSignIn', 'webChangePassword',
  'webSignOut', 'webSignOutAll', 'webJoinSchools', 'webJoinRequest', 'webJoinStatus',
  'webLoad', 'webAdminPage', 'webAdminAction', 'webJoinHistory', 'webViewAs', 'webLeadAction',
  'webRewards', 'webRewardRequest', 'webPostcards', 'webPostcardImage', 'webLogos',
  'webDailyStart', 'webDailyPick', 'webDailyNext', 'webDailyMatch', 'webDailyFinish', 'webDailyTest',
  'webSubmitCheckin'
] as const;
const rpcNames = new Set<string>(RPC_NAMES);

interface AppsScriptRunner {
  withSuccessHandler(handler: (value: unknown) => void): AppsScriptRunner;
  withFailureHandler(handler: (error: unknown) => void): AppsScriptRunner;
  [method: string]: unknown;
}

declare global {
  interface Window {
    google?: { script?: { run?: AppsScriptRunner } };
    START_REACT_API?: { invoke(name: string, args: unknown[]): Promise<unknown> };
  }
}

function asError(value: unknown): Error {
  if (value instanceof Error) return value;
  if (value && typeof value === 'object' && 'message' in value)
    return new Error(String(value.message));
  return new Error(String(value || 'Could not reach START.'));
}

export function invoke<K extends RpcName>(name: K, ...args: RpcContract[K]['args']): Promise<RpcContract[K]['result']> {
  if (!rpcNames.has(name)) return Promise.reject(new Error('Unknown START request: ' + name));
  return new Promise((resolve, reject) => {
    const runner = window.google?.script?.run;
    if (!runner) { reject(new Error('START is unavailable outside Google Apps Script.')); return; }
    let settled = false;
    const timer = window.setTimeout(() => finish(new Error('START took too long. Please try again.'), true), 90000);
    function finish(value: unknown, failed: boolean) {
      if (settled) return;
      settled = true;
      window.clearTimeout(timer);
      if (failed) reject(asError(value)); else resolve(value as RpcContract[K]['result']);
    }
    try {
      const request = runner.withSuccessHandler(value => finish(value, false))
        .withFailureHandler(error => finish(error, true));
      const method = request[name];
      if (typeof method !== 'function') throw new Error('START request is unavailable: ' + name);
      method.apply(request, args);
    } catch (error) { finish(error, true); }
  });
}

window.START_REACT_API = {
  invoke(name, args) {
    if (!rpcNames.has(name)) return Promise.reject(new Error('Unknown START request: ' + name));
    return invoke(name as RpcName, ...args as RpcContract[RpcName]['args']);
  }
};
