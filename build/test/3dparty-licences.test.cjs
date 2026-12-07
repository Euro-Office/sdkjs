/**
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

'use strict';

// The packages ship 3DPARTY.md with LICENSES/, so every listed library needs its text there.

const test   = require('node:test');
const assert = require('node:assert/strict');
const fs     = require('node:fs');
const path   = require('node:path');

const SRC_ROOT = path.resolve(__dirname, '..', '..');

test('every 3DPARTY.md library links an existing text in LICENSES/', () => {
    const lines = fs.readFileSync(path.join(SRC_ROOT, '3DPARTY.md'), 'utf8').split('\n').filter(line => line.startsWith('- '));
    assert.ok(lines.length);
    for (const line of lines) {
        const entry = line.match(/^- (\S+) \((.*)\)$/);
        assert.ok(entry, `unexpected 3DPARTY.md line format: ${line}`);
        const texts = [...entry[2].matchAll(/\]\((LICENSES\/[^)]+)\)/g)].map(m => m[1]);
        assert.ok(texts.length, `${entry[1]} links no text in LICENSES/`);
        for (const text of texts) {
            assert.ok(fs.existsSync(path.join(SRC_ROOT, text)), `${entry[1]}: ${text} is missing`);
        }
    }
});
