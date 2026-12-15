import { afterEach, beforeEach } from 'vitest';

import { scaledTimeout } from './timeouts.js';

// The fast tier runs on every push. A test is designed to finish in FAST_TEST_TARGET_MS on a
// developer machine; past that it is reported, stretched by FC_TEST_TIMEOUT_SCALE like every
// other limit, and including the test's own hooks. Over target: make it faster or move it to a
// `*.slow.test.ts` file (run by `yarn test:slow`).
const FAST_TEST_TARGET_MS = 2_000;

const target = scaledTimeout(FAST_TEST_TARGET_MS);
let started = 0;

beforeEach(() => {
  started = performance.now();
});

afterEach(({ task }) => {
  const elapsed = performance.now() - started;
  if (elapsed > target) {
    process.stderr.write(
      `[fast tier] ${(elapsed / 1000).toFixed(1)}s > ${(target / 1000).toFixed(1)}s: ${task.fullName}\n`,
    );
  }
});
