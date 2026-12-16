import { afterEach, beforeEach } from 'vitest';

import { scaledTimeout } from './timeouts.js';

// The fast tier runs on every push. A test is designed to finish in FAST_TEST_TARGET_MS on a
// developer machine; past that it is reported, and past FAST_TEST_LIMIT_MS it fails. Both are
// stretched by FC_TEST_TIMEOUT_SCALE like every other limit and include the test's own hooks.
// The limit is twice the slowest fast test measured on CI and on a loaded developer machine with
// coverage on (4.2s), so only a real slowdown trips it. Over target: make the test faster or move
// it to a `*.slow.test.ts` file (run by `yarn test:slow`).
const FAST_TEST_TARGET_MS = 2_000;
const FAST_TEST_LIMIT_MS = 8_000;

const target = scaledTimeout(FAST_TEST_TARGET_MS);
const limit = scaledTimeout(FAST_TEST_LIMIT_MS);
let started = 0;

beforeEach(() => {
  started = performance.now();
});

afterEach(({ task }) => {
  const elapsed = performance.now() - started;
  const seconds = (ms: number): string => `${(ms / 1000).toFixed(1)}s`;
  if (elapsed > limit) {
    throw new Error(
      `fast-tier test took ${seconds(elapsed)}, over the ${seconds(limit)} limit: make it faster or move it to a *.slow.test.ts file`,
    );
  }
  if (elapsed > target) {
    process.stderr.write(
      `[fast tier] ${seconds(elapsed)} > ${seconds(target)}: ${task.fullName}\n`,
    );
  }
});
