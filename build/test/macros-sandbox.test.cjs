/**
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

'use strict';

// Runs common/macros.js in a fresh vm context with just enough of the editor
// globals stubbed out to call AscCommon.safePluginEval and
// AscCommon.secureEval. The context's real `document` has a known domain;
// script code only sees the empty `document` passed in as a parameter, so
// reading that domain means the code ran in the global scope.

const test   = require('node:test');
const assert = require('node:assert/strict');
const fs     = require('node:fs');
const path   = require('node:path');
const vm     = require('node:vm');

const MACROS_JS = path.resolve(__dirname, '..', '..', 'common', 'macros.js');
const DOMAIN = 'editor.example.test';

function makeSandbox() {
	const errors = [];
	const context = vm.createContext({
		console: { error: (e) => errors.push(e), log: () => {} },
	});
	context.window = vm.runInContext('this', context);
	vm.runInContext(`
		window.document = { domain: ${JSON.stringify(DOMAIN)} };
		window.AscFonts = { IsCheckSymbols: false };
		window.AscDFH = {
			changesFactory: {},
			changesRelationMap: {},
			CChangesBaseStringProperty: function() {},
		};
		window.AscCommon = {
			c_oEditorId: { Word: 0, Spreadsheet: 1, Presentation: 2 },
			parseJSDoc: function() { return []; },
		};
		window.g_asc_plugins = {
			api: {
				editorId: 0,
				getJsApi: function() { return { GetDocument: function() { return {}; } }; },
			},
		};
	`, context);
	vm.runInContext(fs.readFileSync(MACROS_JS, 'utf8'), context, { filename: MACROS_JS });

	const macro = (code) => context.AscCommon.safePluginEval(code);
	const script = (code, params, thisArg, isNoStrict) =>
		context.AscCommon.secureEval(code, params, thisArg, isNoStrict);
	return { context, errors, macro, script };
}

const FROM_STRING = {
	'function':        '(function(){}).constructor("return document.domain")()',
	'generator':       '(function*(){}).constructor("yield document.domain")().next().value',
	'async function':  '(async function(){}).constructor("return document.domain")()',
	'async generator': '(async function*(){}).constructor("yield document.domain")()',
	'indirect eval':   '(0, eval)("document.domain")',
	'eval alias':      'eval("(0, eval)")("document.domain")',
};

async function settle(value) {
	value = await value;
	if (value && typeof value.next === 'function')
		value = (await value.next()).value;
	return value;
}

for (const [kind, expr] of Object.entries(FROM_STRING)) {
	test(`${kind} code from a string runs in the macro scope`, async () => {
		const { macro } = makeSandbox();
		assert.notEqual(await settle(macro(`try { ${expr} } catch (e) { "error" }`)), DOMAIN);
	});

	for (const isNoStrict of [false, true]) {
		test(`${kind} code from a string runs in the script scope (${isNoStrict ? 'sloppy' : 'strict'})`, async () => {
			const { script } = makeSandbox();
			assert.notEqual(await settle(script(`try { ${expr} } catch (e) { "error" }`, {}, {}, isNoStrict)), DOMAIN);
		});
	}
}

test('a macro runs in strict mode with this === null and returns its value', () => {
	const { errors, macro } = makeSandbox();
	assert.equal(macro('this === null'), true);
	assert.equal(macro('(function(){ return this; })() === undefined'), true);
	assert.equal(macro('var a = 5; a * 2'), 10);
	assert.equal(macro('typeof document.domain'), 'undefined');
	assert.deepEqual(errors, []);
});

test('a script gets its parameters and this', () => {
	const { errors, script } = makeSandbox();
	const doc = { name: 'doc' };
	assert.equal(script('this === doc && answer', { doc, answer: 42 }, doc), 42);
	assert.equal(script('this === doc && answer', { doc, answer: 42 }, doc, true), 42);
	assert.equal(script('typeof window.document', {}, doc, true), 'undefined');
	assert.deepEqual(errors, []);
});

test('editor code can still use Function, eval and generators after a macro', async () => {
	const { context, macro } = makeSandbox();
	macro('1');
	const r = vm.runInContext(`({
		fn: new Function("return 40 + 2")(),
		direct: eval("1 + 1"),
		indirect: (0, eval)("2 + 2"),
		generator: (function*(){ yield 3; })().next().value,
		ctorNames: [function(){}, function*(){}, async function(){}, async function*(){}]
			.map(function(f) { return f.constructor.name; }).join(),
	})`, context);
	assert.deepEqual({ ...r }, {
		fn: 42, direct: 2, indirect: 4, generator: 3,
		ctorNames: 'Function,GeneratorFunction,AsyncFunction,AsyncGeneratorFunction',
	});
	assert.equal(await vm.runInContext('(async function(){}).constructor("return 5")()', context), 5);
});

for (const [name, code] of Object.entries({
	'import()':           'import("data:text/javascript,1")',
	'import declaration': 'import x from "data:text/javascript,1"',
})) {
	test(`${name} is refused before the macro runs`, () => {
		const { errors, macro } = makeSandbox();
		assert.equal(macro(code), undefined);
		assert.equal(errors.length, 1);
		assert.match(String(errors[0] && errors[0].message), /import(\(\))? is not allowed/);
	});
}

test('words that only contain "import" are fine', () => {
	const { errors, macro } = makeSandbox();
	assert.equal(macro('var important = 1, imports = 2; important + imports'), 3);
	assert.deepEqual(errors, []);
});
