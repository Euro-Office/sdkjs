/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

'use strict';
// Tests for pdf/src/forms/sandbox/formScriptAFParser.js: wizard-generated AF*
// scripts are recognized (and run synchronously by EvalScript); everything
// else must be rejected so it goes to the sandbox Worker.
const { test } = require('node:test');
const assert = require('node:assert');
const { parse } = require('../src/forms/sandbox/formScriptAFParser.js');

test('wizard format/keystroke scripts', () => {
	assert.deepStrictEqual(parse('AFNumber_Format(2, 0, 0, 0, "\u20ac", true);'),
		[{ fn: 'AFNumber_Format', args: [2, 0, 0, 0, '\u20ac', true] }]);
	assert.deepStrictEqual(parse('AFDate_FormatEx("dd.mm.yyyy");'),
		[{ fn: 'AFDate_FormatEx', args: ['dd.mm.yyyy'] }]);
	assert.deepStrictEqual(parse("AFSpecial_KeystrokeEx('999-99-9999')"),
		[{ fn: 'AFSpecial_KeystrokeEx', args: ['999-99-9999'] }]);
	assert.deepStrictEqual(parse('AFPercent_Keystroke(2, 0)'),
		[{ fn: 'AFPercent_Keystroke', args: [2, 0] }]);
});

test('calculate with new Array and array literals', () => {
	assert.deepStrictEqual(parse('AFSimple_Calculate("SUM", new Array ("Text1", "Text2"));'),
		[{ fn: 'AFSimple_Calculate', args: ['SUM', ['Text1', 'Text2']] }]);
	assert.deepStrictEqual(parse('AFSimple_Calculate("AVG", ["a.b", "c"]);'),
		[{ fn: 'AFSimple_Calculate', args: ['AVG', ['a.b', 'c']] }]);
	assert.deepStrictEqual(parse('AFSimple_Calculate("SUM", new Array())'),
		[{ fn: 'AFSimple_Calculate', args: ['SUM', []] }]);
});

test('validate with numbers, negatives, decimals, null', () => {
	assert.deepStrictEqual(parse('AFRange_Validate(true, -10.5, true, 1e3);'),
		[{ fn: 'AFRange_Validate', args: [true, -10.5, true, 1000] }]);
	assert.deepStrictEqual(parse('AFRange_Validate(false, null, true, .5)'),
		[{ fn: 'AFRange_Validate', args: [false, null, true, 0.5] }]);
});

test('several calls, whitespace, newlines and stray semicolons', () => {
	assert.deepStrictEqual(parse('\n AFNumber_Keystroke(2,0,0,0,"",true);\r\n;;AFNumber_Format(2,0,0,0,"",true)\n'), [
		{ fn: 'AFNumber_Keystroke', args: [2, 0, 0, 0, '', true] },
		{ fn: 'AFNumber_Format', args: [2, 0, 0, 0, '', true] },
	]);
});

test('string escapes', () => {
	assert.deepStrictEqual(parse('AFDate_FormatEx("dd\\/mm\\/yy\\\\")'),
		[{ fn: 'AFDate_FormatEx', args: ['dd/mm/yy\\'] }]);
	// an escape can still not smuggle in a character the type rejects
	assert.strictEqual(parse('AFDate_FormatEx("a\\"b")'), null);
	assert.strictEqual(parse('AFDate_FormatEx("a\\nb")'), null);
});

test('arguments are checked against the function signature', () => {
	// numeric strings, format indexes and 0/1 flags as some generators write them
	assert.deepStrictEqual(parse('AFRange_Validate(1, "10", 0, "0")'),
		[{ fn: 'AFRange_Validate', args: [1, '10', 0, '0'] }]);
	assert.deepStrictEqual(parse('AFDate_Format(2)'), [{ fn: 'AFDate_Format', args: [2] }]);
	assert.deepStrictEqual(parse('AFNumber_Format(2)'), [{ fn: 'AFNumber_Format', args: [2] }]);
	// decimal places up to Excel's limit of 30
	assert.deepStrictEqual(parse('AFNumber_Format(30, 0, 0, 0, "", true)'), [{ fn: 'AFNumber_Format', args: [30, 0, 0, 0, '', true] }]);
	assert.deepStrictEqual(parse('AFPercent_Format("0", 0)'), [{ fn: 'AFPercent_Format', args: ['0', 0] }]);

	const rejected = [
		// markup in a string that ends up in an editor alert (GHSA review finding 1)
		'AFRange_Validate(true, "<img src=x onerror=alert(1)>", false, 0);',
		'AFRange_Validate(true, 0, true, "<b>1</b>");',
		'AFSpecial_KeystrokeEx("<img src=x onerror=alert(1)>");',
		'AFDate_KeystrokeEx("dd\' onmouseover=\'x");',
		'AFDate_Keystroke("&lt;");',
		'AFNumber_Format(2, 0, 0, 0, "<svg onload=alert(1)>", true);',
		'AFTime_FormatEx("HH:MM`");',
		// wrong types
		'AFRange_Validate("yes", 0, false, 0);',
		'AFRange_Validate(true, [1], false, 0);',
		'AFRange_Validate(true, "1; alert(1)", false, 0);',
		'AFSpecial_Format("zip");',
		'AFNumber_Format("2", 0, 0, 0, 5, true);',
		'AFSimple_Calculate("EVAL", ["a"]);',
		'AFSimple_Calculate("SUM", "a, b");',
		'AFSimple_Calculate("SUM", [1, 2]);',
		// decimal places the number formats would repeat that many times
		'AFNumber_Format(1e9, 0, 0, 0, "", true);',
		'AFNumber_Keystroke(31, 0, 0, 0, "", true);',
		'AFPercent_Format("100000000", 0);',
		'AFPercent_Keystroke(1e300, 0);',
		// too many arguments
		'AFPercent_Format(2, 0, 1);',
		'AFRange_Validate(true, 0, true, 100, "x");',
		'AFDate_FormatEx("' + 'd'.repeat(300) + '");',
	];
	for (const s of rejected)
		assert.strictEqual(parse(s), null, 'should reject: ' + s.slice(0, 60));
});

test('anything that is not a pure AF literal call is rejected', () => {
	const rejected = [
		'',
		';',
		'event.value = 1;',
		'AFNumber_Format(2, x);',
		'AFNumber_Format(2, 0) + 1;',
		'AFNumber_Format(2, 0); event.rc = false;',
		'AFNumber_Format.constructor("return this")();',
		'AFNumber_Format(2, 0, (function(){return this})());',
		'AFNumber_Format(`tpl`);',
		'AFNumber_Format("unterminated);',
		'AFNumber_Format("bad \\x41 escape");',
		'AFNumber_Format(2) // comment',
		'/* c */ AFNumber_Format(2)',
		'AFNumber_Format(2',
		'AFNumber_Format(2,)',
		'AFSimple_Calculate("SUM", [["nested"]]);',
		'AFSimple_Calculate("SUM", new Foo("a"));',
		'constructor(1);',
		'__proto__(1);',
		'alert(1);',
		'app.alert(1);',
		'AFnumber_format(2);',
		'AFNumber_Format(-);',
		'AFNumber_Format(2, 0, 0, 0, "' + 'x'.repeat(5000) + '");',
		null,
		undefined,
		42,
	];
	for (const s of rejected)
		assert.strictEqual(parse(s), null, 'should reject: ' + String(s).slice(0, 60));
});
