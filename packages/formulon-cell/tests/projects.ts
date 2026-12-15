import { readdirSync, readFileSync } from 'node:fs';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

const packageDir = resolve(dirname(fileURLToPath(import.meta.url)), '..');

/** Unit directories whose files pass in shuffled order without per-file isolation. */
export const SHARED_GRAPH_DIRS = [
  'engine',
  'styles',
  'store',
  'format',
  'i18n',
  'charts',
  'commands',
  'render',
] as const;

/** A module mock only replaces modules imported after it, so a file that mocks needs its own graph. */
export const MODULE_MOCK = /\bvi\.(mock|doMock)\(/;

/** Package-relative fast test files of the shared directories that do not mock a module. */
export const sharedGraphTestFiles = (): string[] =>
  SHARED_GRAPH_DIRS.flatMap((dir) =>
    readdirSync(resolve(packageDir, 'tests/unit', dir), { recursive: true, encoding: 'utf8' }).map(
      (file) => `tests/unit/${dir}/${file}`,
    ),
  ).filter(
    (file) =>
      file.endsWith('.test.ts') &&
      !file.endsWith('.slow.test.ts') &&
      !MODULE_MOCK.test(readFileSync(resolve(packageDir, file), 'utf8')),
  );
