/**
 * Copyright (c) 2026 JBC Tech Solutions, LLC
 * Licensed under the MIT License. See LICENSE file in the project root.
 */

/**
 * The plugin's agent skill names tools and their fields in prose. Renaming or
 * removing one would leave agents calling something that doesn't exist, so every
 * backticked snake_case name in the skill must be a real tool or input field.
 */

import { readdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, it, expect } from 'vitest';
import { allToolDefinitions } from '../../../src/registry/all-tools.js';
import { toInputSchema } from '../../../src/registry/registry.js';

const SKILL_DIR = join(__dirname, '../../../plugin/skills/office-365-assistant');

describe('office-365-assistant skill', () => {
  it('only names tools and fields that exist', () => {
    const known = new Set<string>();
    for (const def of allToolDefinitions()) {
      known.add(def.name);
      // Some schemas are unions, so collect property names at any depth.
      JSON.stringify(toInputSchema(def.input), (_key, value: unknown) => {
        if (value !== null && typeof value === 'object' && 'properties' in value) {
          Object.keys(value.properties as object).forEach((name) => known.add(name));
        }
        return value;
      });
    }

    const files = readdirSync(SKILL_DIR, { recursive: true, encoding: 'utf8' }).filter((f) => f.endsWith('.md'));
    const named = files.flatMap((f) =>
      [...readFileSync(join(SKILL_DIR, f), 'utf8').matchAll(/`([a-z]+(?:_[a-z]+)+)`/g)].map((m) => m[1]!),
    );

    expect(named.length).toBeGreaterThan(50);
    expect(named.filter((name) => !known.has(name))).toEqual([]);
  });
});
