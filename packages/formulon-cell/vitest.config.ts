import { configDefaults, defineConfig } from 'vitest/config';

import { entryAliases } from './tests/entry-aliases.js';
import { sharedGraphTestFiles } from './tests/projects.js';
import { scaledTimeout } from './tests/timeouts.js';

const include = [
  'tests/**/*.test.ts',
  'tests/**/*.test.tsx',
  'tests/**/*.test.mjs',
  '../formulon-cell-react/tests/**/*.test.tsx',
  '../formulon-cell-vue/tests/**/*.test.ts',
  '../../tests/e2e-shared/unit/**/*.test.ts',
];
// Consumer tests run through the entry points under their own config (tests/api/vitest.api.config.ts).
const exclude = [...configDefaults.exclude, 'tests/api/**'];
const slow = ['**/*.slow.test.ts', '**/*.slow.test.tsx', '**/*.slow.test.mjs'];
const shared = sharedGraphTestFiles();

export default defineConfig({
  resolve: { alias: entryAliases },
  test: {
    environment: 'happy-dom',
    setupFiles: ['./tests/setup.ts'],
    globals: false,
    // Full-mount tests take ~1s locally but exceed 5s on contended CI runners
    // under coverage; the timeout only has to catch hangs.
    testTimeout: scaledTimeout(15_000),
    hookTimeout: scaledTimeout(10_000),
    coverage: {
      provider: 'v8',
      include: ['src/**/*.ts'],
      exclude: ['src/**/*.d.ts', 'src/**/index.ts', 'src/vite-env.d.ts'],
      reporter: process.env.CI ? ['text', 'lcov'] : ['text', 'html', 'lcov'],
      // Held by the fast tier alone, so a per-push run guards the same floor as the whole suite.
      thresholds: { statements: 90.1, branches: 82.1, functions: 91, lines: 93.17 },
    },
    // `fast:*` runs on every push; `slow` (`*.slow.test.ts`) nightly and before a release.
    projects: [
      {
        extends: true,
        test: {
          name: 'fast:shared',
          include: shared,
          setupFiles: ['./tests/fast-tier.ts'],
          isolate: false,
        },
      },
      {
        extends: true,
        test: {
          name: 'fast:isolated',
          include,
          exclude: [...exclude, ...slow, ...shared],
          setupFiles: ['./tests/fast-tier.ts'],
        },
      },
      { extends: true, test: { name: 'slow', include: slow, exclude } },
    ],
  },
});
