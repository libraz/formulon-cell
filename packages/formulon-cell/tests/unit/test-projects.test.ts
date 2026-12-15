import { readdirSync, readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { MODULE_MOCK, SHARED_GRAPH_DIRS, sharedGraphTestFiles } from '../projects.js';

// Any spelling of a module mock, looser than the routing pattern, so a drift in either shows here.
const ANY_MODULE_MOCK = /\bvi\s*\.\s*(mock|doMock|unmock|doUnmock)\s*\(/;

describe('shared-graph test project', () => {
  const shared = sharedGraphTestFiles();

  it('keeps the known module-mocking files out of the shared graph', () => {
    for (const file of [
      'tests/unit/engine/loader.test.ts',
      'tests/unit/commands/clipboard/drawing-paste.test.ts',
      'tests/unit/render/grid/cells-paint-cost.test.ts',
    ]) {
      expect(MODULE_MOCK.test(readFileSync(file, 'utf8')), file).toBe(true);
      expect(shared, file).not.toContain(file);
    }
  });

  it('holds no file that mocks a module, and every other test file of its directories', () => {
    expect(shared.filter((file) => ANY_MODULE_MOCK.test(readFileSync(file, 'utf8')))).toEqual([]);
    for (const dir of SHARED_GRAPH_DIRS) {
      const files = readdirSync(`tests/unit/${dir}`, { recursive: true, encoding: 'utf8' })
        .map((file) => `tests/unit/${dir}/${file}`)
        .filter((file) => file.endsWith('.test.ts') && !file.endsWith('.slow.test.ts'));
      const mocking = files.filter((file) => ANY_MODULE_MOCK.test(readFileSync(file, 'utf8')));
      expect(shared.filter((file) => file.startsWith(`tests/unit/${dir}/`)).sort(), dir).toEqual(
        files.filter((file) => !mocking.includes(file)).sort(),
      );
    }
  });
});
