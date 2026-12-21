import type { DevicePollResponse, SignInResult } from '@outlook-mcp/shared';

export interface DeviceWaitOptions {
  handle: string;
  /** Seconds between polls, as Microsoft asked. */
  interval: number;
  /** Seconds until the code expires. */
  expiresIn: number;
  poll: (handle: string) => Promise<DevicePollResponse>;
  /** Waits `ms`; replaced in tests. */
  sleep?: (ms: number) => Promise<void>;
  /** Stops waiting when it becomes true, e.g. when the user starts over. */
  cancelled?: () => boolean;
  now?: () => number;
}

const defaultSleep = (ms: number) => new Promise<void>((resolve) => setTimeout(resolve, ms));

/** Polls until the user has entered the code and signed in. Resolves to null when cancelled. */
export async function waitForDevice(options: DeviceWaitOptions): Promise<SignInResult | null> {
  const { poll, handle, sleep = defaultSleep, cancelled = () => false, now = Date.now } = options;
  const deadline = now() + options.expiresIn * 1000;
  const interval = Math.max(1, options.interval) * 1000;
  while (!cancelled()) {
    if (now() >= deadline) throw new Error('The code expired before the sign-in was finished. Start again.');
    await sleep(interval);
    if (cancelled()) break;
    const outcome = await poll(handle);
    if (outcome.status === 'done') return { token: outcome.token, account: outcome.account };
  }
  return null;
}
