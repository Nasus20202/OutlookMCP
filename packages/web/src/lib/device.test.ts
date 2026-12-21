import { describe, expect, it, vi } from 'vitest';

import { waitForDevice } from './device';

const done = { status: 'done' as const, token: 't', account: { name: 'Ann', email: 'a@x' } };

describe('waitForDevice', () => {
  it('polls at the interval until the sign-in is done', async () => {
    const poll = vi.fn().mockResolvedValueOnce({ status: 'pending' }).mockResolvedValueOnce(done);
    const sleep = vi.fn().mockResolvedValue(undefined);
    const result = await waitForDevice({ handle: 'h', interval: 5, expiresIn: 900, poll, sleep });
    expect(result).toEqual({ token: 't', account: { name: 'Ann', email: 'a@x' } });
    expect(poll).toHaveBeenCalledTimes(2);
    expect(poll).toHaveBeenCalledWith('h');
    expect(sleep).toHaveBeenCalledWith(5000);
  });

  it('waits at least a second between polls', async () => {
    const sleep = vi.fn().mockResolvedValue(undefined);
    await waitForDevice({ handle: 'h', interval: 0, expiresIn: 9, poll: () => Promise.resolve(done), sleep });
    expect(sleep).toHaveBeenCalledWith(1000);
  });

  it('gives up when the code expires', async () => {
    let now = 0;
    const sleep = (ms: number) => {
      now += ms;
      return Promise.resolve();
    };
    const poll = () => Promise.resolve({ status: 'pending' as const });
    await expect(
      waitForDevice({ handle: 'h', interval: 5, expiresIn: 12, poll, sleep, now: () => now }),
    ).rejects.toThrow(/expired/);
  });

  it('stops quietly when cancelled, before or after a wait', async () => {
    const poll = vi.fn();
    expect(
      await waitForDevice({ handle: 'h', interval: 1, expiresIn: 9, poll, cancelled: () => true }),
    ).toBeNull();
    let cancelled = false;
    const sleep = () => {
      cancelled = true;
      return Promise.resolve();
    };
    expect(
      await waitForDevice({
        handle: 'h',
        interval: 1,
        expiresIn: 9,
        poll,
        sleep,
        cancelled: () => cancelled,
      }),
    ).toBeNull();
    expect(poll).not.toHaveBeenCalled();
  });

  it('passes poll errors on', async () => {
    const poll = () => Promise.reject(new Error('declined'));
    await expect(
      waitForDevice({ handle: 'h', interval: 1, expiresIn: 9, poll, sleep: () => Promise.resolve() }),
    ).rejects.toThrow('declined');
  });

  it('really waits by default', async () => {
    vi.useFakeTimers();
    try {
      const waiting = waitForDevice({
        handle: 'h',
        interval: 1,
        expiresIn: 9,
        poll: () => Promise.resolve(done),
      });
      await vi.advanceTimersByTimeAsync(1000);
      expect(await waiting).toMatchObject({ token: 't' });
    } finally {
      vi.useRealTimers();
    }
  });
});
