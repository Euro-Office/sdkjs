/**
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

'use strict';

// The lint gate passes on the baseline state and fails on a new error, a
// function that got more complex, a new over-threshold function, an inline
// eslint comment and an improvement that is not in the baseline yet.

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const { run, compare, toBaselines } = require('../scripts/lint.cjs');

const REPO_ROOT = path.resolve(__dirname, '..', '..');

const complexFn = (name, branches) => `${name} = function (a) {\n` +
	Array.from({ length: branches }, (_, i) => `\tif (a === ${i}) { return ${i}; }\n`).join('') +
	'\treturn -1;\n};\n';

function fixture() {
	const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'sdkjs-lint-'));
	fs.copyFileSync(path.join(REPO_ROOT, 'eslint.config.mjs'), path.join(dir, 'eslint.config.mjs'));
	fs.mkdirSync(path.join(dir, 'word'));
	return dir;
}

const BASE = 'function a() {\n\treturn 1;\n\tvar dead = 2;\n}\n' + complexFn('Foo.prototype.bar', 25);

async function gate(dir, source, options = {}) {
	fs.writeFileSync(path.join(dir, 'word', 'a.js'), source);
	const out = [];
	const code = await run({ cwd: dir, patterns: ['word'], log: (line) => out.push(line), ...options });
	return { code, out: out.join('\n') };
}

const readBaseline = (dir) => fs.readFileSync(path.join(dir, 'eslint-metrics-baseline.json'), 'utf8');

test('lint gate ratchets errors and metrics against the baseline', async (t) => {
	const dir = fixture();
	t.after(() => fs.rmSync(dir, { recursive: true, force: true }));

	fs.writeFileSync(path.join(dir, 'word', 'a.js'), BASE);
	assert.equal(await run({ cwd: dir, patterns: ['word'], update: true, accept: true, log: () => {} }), 0);
	const baseline = JSON.parse(fs.readFileSync(path.join(dir, 'eslint-metrics-baseline.json'), 'utf8'));
	assert.deepEqual(baseline.complexity, { 'word/a.js | Foo.prototype.bar = function (a) {': 26 });

	assert.equal((await gate(dir, BASE)).code, 0, 'baseline state passes');
	assert.equal((await gate(dir, '// moved down\n\n' + BASE)).code, 0, 'line shifts pass');

	const unreachable = await gate(dir, BASE + 'function b() {\n\treturn;\n\tb();\n}\n');
	assert.equal(unreachable.code, 1);
	assert.match(unreachable.out, /no-unreachable/);

	const worse = await gate(dir, BASE.replace(complexFn('Foo.prototype.bar', 25), complexFn('Foo.prototype.bar', 27)));
	assert.equal(worse.code, 1);
	assert.match(worse.out, /Got worse, baseline 26/);

	const added = await gate(dir, BASE + complexFn('Foo.prototype.baz', 21));
	assert.equal(added.code, 1);
	assert.match(added.out, /complexity of 22\. Maximum allowed is 20\. New/);

	const disabled = await gate(dir, BASE + 'function b() {\n\treturn;\n\t// eslint-disable-next-line no-unreachable\n\tb();\n}\n');
	assert.equal(disabled.code, 1, 'eslint-disable comments do not hide errors');
	const reconfigured = await gate(dir, '/* eslint complexity: ["warn", 1000] */\n' + BASE.replace(complexFn('Foo.prototype.bar', 25), complexFn('Foo.prototype.bar', 27)));
	assert.equal(reconfigured.code, 1, 'eslint config comments do not lift a threshold');
	assert.match(reconfigured.out, /Got worse, baseline 26/);

	const better = BASE.replace('\tvar dead = 2;\n', '').replace(complexFn('Foo.prototype.bar', 25), complexFn('Foo.prototype.bar', 22));
	const improved = await gate(dir, better);
	assert.equal(improved.code, 1, 'improvements fail until the baseline shrinks');
	assert.match(improved.out, /2 baseline entries improved/);
	assert.equal((await gate(dir, better, { update: true })).code, 0);
	assert.equal((await gate(dir, better)).code, 0, 'shrunk baseline passes');
	assert.match(readBaseline(dir), /: 23\n/);
});

test('lint:update refuses regressions unless accepted', async (t) => {
	const dir = fixture();
	t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
	assert.equal((await gate(dir, BASE, { update: true, accept: true })).code, 0);
	const before = readBaseline(dir);

	const worse = BASE.replace('\tvar dead = 2;\n', '').replace(complexFn('Foo.prototype.bar', 25), complexFn('Foo.prototype.bar', 27)) + complexFn('Foo.prototype.baz', 21);
	const refused = await gate(dir, worse, { update: true });
	assert.equal(refused.code, 1);
	assert.match(refused.out, /Not updating: 2 new lint problems/);
	assert.equal(readBaseline(dir), before, 'nothing written, not even the improvement');

	assert.equal((await gate(dir, worse, { update: true, accept: true })).code, 0);
	assert.equal((await gate(dir, worse)).code, 0);
});

test('repeated first lines keep their keys when a twin drops under the threshold', async (t) => {
	const dir = fixture();
	t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
	const twins = (first, second) => complexFn('Foo.prototype.bar', first) + complexFn('Foo.prototype.bar', second);
	assert.equal((await gate(dir, twins(25, 22), { update: true, accept: true })).code, 0);
	const result = await gate(dir, twins(5, 24));
	assert.equal(result.code, 1);
	assert.match(result.out, /complexity of 25\. .* Got worse, baseline 23/, 'second twin is compared with itself');
});

test('lint:update never raises a value within the line slack, also with --accept', () => {
	const collected = { errors: {}, metrics: { 'max-lines': { k: { value: 10500 } } } };
	const updated = (old) => toBaselines(collected, { 'max-lines': { k: old } }).baseline['max-lines'].k;
	assert.equal(updated(10000), 10000, 'growth within slack keeps the baseline');
	assert.equal(updated(11000), 10500, 'improvement shrinks it');
	assert.equal(updated(9000), 10500, 'accepted regression raises it');
});

test('lint:update writes nothing while a file has a parse error', async (t) => {
	const dir = fixture();
	t.after(() => fs.rmSync(dir, { recursive: true, force: true }));
	assert.equal((await gate(dir, BASE, { update: true, accept: true })).code, 0);
	const before = readBaseline(dir);
	const broken = await gate(dir, BASE + 'function (', { update: true, accept: true });
	assert.equal(broken.code, 1);
	assert.match(broken.out, /Not updating: 1 parse errors/);
	assert.equal(readBaseline(dir), before);
});

test('line counts get 10% slack, complexity none', async () => {
	const entry = (rule, value) => ({ errors: {}, metrics: { [rule]: { k: { value, msg: { ruleId: rule, message: rule } } } } });
	const base = { 'max-lines': { k: 10000 }, 'max-lines-per-function': { k: 400 }, 'complexity': { k: 30 } };
	assert.equal(compare(entry('max-lines', 11000), {}, base).failures.length, 0);
	assert.equal(compare(entry('max-lines', 11001), {}, base).failures.length, 1);
	assert.equal(compare(entry('max-lines-per-function', 440), {}, base).failures.length, 0);
	assert.equal(compare(entry('max-lines-per-function', 441), {}, base).failures.length, 1);
	assert.equal(compare(entry('complexity', 31), {}, base).failures.length, 1);
});
