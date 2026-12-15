import { existsSync, readdirSync, readFileSync, statSync } from 'node:fs';
import { relative, resolve } from 'node:path';
import { describe, expect, it } from 'vitest';
import type { Strings } from '../../src/i18n/strings/types.js';
import { dictionaries } from '../../src/i18n/strings.js';
import {
  dictionaryLabel,
  LOCALE_SURFACE_FACTORIES,
  LOCALE_SURFACE_LOCALES,
  LOCALE_SURFACE_SECTIONS,
  LOCALE_SURFACE_SHELL_FACTORIES,
  LOCALE_SURFACE_TOOLBAR_ROUTES,
  LOCALE_SURFACE_TOOLBAR_UNAVAILABLE,
  type LocaleSurfaceSection,
} from '../test-utils/locale-surface-manifest.js';

// Vitest serves transformed modules with a non-file `import.meta.url`; the
// package test command runs from this workspace package, so cwd is the stable
// source anchor for the source-level manifest.
const sourceRoot =
  [resolve(process.cwd(), 'src'), resolve(process.cwd(), 'packages/formulon-cell/src')].find(
    (candidate) => existsSync(candidate),
  ) ?? resolve(process.cwd(), 'src');

const asPosix = (path: string): string => path.replaceAll('\\', '/');

function sourceFiles(root: string): string[] {
  const result: string[] = [];
  for (const entry of readdirSync(root, { withFileTypes: true })) {
    const path = resolve(root, entry.name);
    if (entry.isDirectory()) result.push(...sourceFiles(path));
    else if (entry.isFile() && path.endsWith('.ts')) result.push(path);
  }
  return result;
}

function sourceText(relativePath: string): string {
  return readFileSync(resolve(sourceRoot, relativePath), 'utf8');
}

function relativeSource(path: string): string {
  return asPosix(relative(sourceRoot, path));
}

function stringLeaves(value: unknown, prefix = ''): Map<string, string> {
  const result = new Map<string, string>();
  if (typeof value === 'string') {
    result.set(prefix, value);
    return result;
  }
  if (Array.isArray(value)) {
    value.forEach((item, index) => {
      for (const [path, leaf] of stringLeaves(item, `${prefix}[${index}]`)) {
        result.set(path, leaf);
      }
    });
    return result;
  }
  if (!value || typeof value !== 'object') return result;
  for (const [key, child] of Object.entries(value)) {
    const path = prefix ? `${prefix}.${key}` : key;
    for (const [leafPath, leaf] of stringLeaves(child, path)) result.set(leafPath, leaf);
  }
  return result;
}

function placeholderSet(value: string): string[] {
  return [...value.matchAll(/\{[^{}]+\}/g)].map((match) => match[0]).sort();
}

function sectionValue(strings: Strings, section: LocaleSurfaceSection): unknown {
  let value: unknown = strings;
  for (const key of section.split('.')) {
    value = (value as Record<string, unknown> | undefined)?.[key];
  }
  return value;
}

describe('seven-language locale surface manifest', () => {
  it('keeps every dictionary section complete and placeholder-compatible', () => {
    expect(LOCALE_SURFACE_LOCALES).toHaveLength(7);
    expect(Object.keys(dictionaries).sort()).toEqual([...LOCALE_SURFACE_LOCALES].sort());
    const topLevel = [...new Set(LOCALE_SURFACE_SECTIONS.map((section) => section.split('.')[0]))];
    expect(Object.keys(dictionaries.en).sort()).toEqual(topLevel.sort());

    const baseline = stringLeaves(dictionaries.en);
    expect(baseline.size).toBeGreaterThan(2_000);
    for (const locale of LOCALE_SURFACE_LOCALES) {
      const leaves = stringLeaves(dictionaries[locale]);
      for (const [path, english] of baseline) {
        const translated = leaves.get(path);
        expect(translated, `${locale}:${path}`).toBeDefined();
        expect(translated, `${locale}:${path}`).not.toBe('');
        expect(placeholderSet(translated ?? ''), `${locale}:${path}`).toEqual(
          placeholderSet(english),
        );
      }
      for (const section of LOCALE_SURFACE_SECTIONS) {
        const value = sectionValue(dictionaries[locale], section);
        expect(value, `${locale}:${section}`).toBeTruthy();
      }
    }
  });

  it('classifies every shared-shell caller and manual locale surface in source', () => {
    const allFactories = [...LOCALE_SURFACE_FACTORIES];
    expect(new Set(allFactories.map((factory) => factory.id)).size).toBe(allFactories.length);
    expect(new Set(allFactories.map((factory) => factory.source)).size).toBeGreaterThan(30);
    for (const factory of allFactories) {
      const path = resolve(sourceRoot, factory.source);
      expect(statSync(path).isFile(), factory.id).toBe(true);
      expect(sourceText(factory.source), factory.id).toContain(factory.marker);
      expect(LOCALE_SURFACE_SECTIONS).toContain(factory.section);
      if (factory.runtime === 'unavailable') expect(factory.reason).toBeTruthy();
    }

    const discoveredShellCallers = sourceFiles(sourceRoot)
      .filter((path) => readFileSync(path, 'utf8').includes('createDialogShell'))
      .map(relativeSource)
      .filter((path) => path !== 'interact/dialog-shell.ts' && path !== 'toolbar/dialogs/shell.ts')
      .sort();
    const manifestShellCallers = LOCALE_SURFACE_SHELL_FACTORIES.map(
      (factory) => factory.source,
    ).sort();
    expect(discoveredShellCallers).toEqual(manifestShellCallers);
  });

  it('keeps every mounted toolbar route and unavailable browser boundary explicit', () => {
    const factoryIds = new Set(LOCALE_SURFACE_FACTORIES.map((factory) => factory.id));
    const routeIds = new Set(LOCALE_SURFACE_TOOLBAR_ROUTES.map((route) => route.id));
    expect(routeIds.size).toBe(LOCALE_SURFACE_TOOLBAR_ROUTES.length);
    expect(LOCALE_SURFACE_TOOLBAR_ROUTES.length).toBeGreaterThanOrEqual(15);
    for (const route of LOCALE_SURFACE_TOOLBAR_ROUTES) {
      expect(factoryIds, route.id).toContain(route.factoryId);
      expect(LOCALE_SURFACE_SECTIONS, route.id).toContain(route.section);
      expect(route.titlePath, route.id).toContain('.');
      if (route.kind === 'dynamic-menu') {
        expect(route.menuId, route.id).toBeTruthy();
        expect(route.actionAttr, route.id).toBeTruthy();
        expect(route.action, route.id).toBeTruthy();
      }
      if (route.kind === 'ribbon-select') expect(route.controlValue, route.id).toBeTruthy();
    }
    for (const boundary of LOCALE_SURFACE_TOOLBAR_UNAVAILABLE) {
      expect(LOCALE_SURFACE_SECTIONS, boundary.id).toContain(boundary.section);
      expect(boundary.reason, boundary.id).toMatch(/\S/);
    }
    // The mounted click paths run in two locales; every locale still names each route's dialog.
    for (const locale of LOCALE_SURFACE_LOCALES) {
      for (const route of LOCALE_SURFACE_TOOLBAR_ROUTES) {
        expect(
          () => dictionaryLabel(dictionaries[locale], route.titlePath),
          `${locale}:${route.id}`,
        ).not.toThrow();
      }
    }
  });
});
