/**
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

'use strict';

const { test } = require('node:test');
const assert = require('node:assert');
const fs = require('node:fs');
const { generate, OUTPUT } = require('../scripts/gen-form-sandbox-worker.cjs');

test('formScriptSandboxWorkerBlob.js matches its sources (run `npm run gen:form-sandbox`)', () => {
	assert.strictEqual(fs.readFileSync(OUTPUT, 'utf8'), generate());
});

test('the generated blob is ASCII-only', () => {
	assert.ok(!/[^\x00-\x7f]/.test(generate()));
});
