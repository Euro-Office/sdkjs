/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

/*
 * Recognizes form scripts that consist only of calls to the built-in AF*
 * functions with literal arguments, e.g. the scripts the Acrobat format/
 * validate/calculate wizards generate:
 *
 *   AFNumber_Format(2, 0, 0, 0, "$", true);
 *   AFSimple_Calculate("SUM", new Array ("a", "b"));
 *
 * Such a script is parsed here, never evaluated, so it can run synchronously on
 * the main thread by calling the trusted AF functions directly. Anything else
 * (identifiers, member access, operators, comments, unknown functions, or
 * arguments that do not match the function's AF_ARGS types) makes parse()
 * return null and the script is run in the sandbox Worker instead.
 */
(function (root, factory) {
	if (typeof module === 'object' && module.exports) module.exports = factory();
	else { root.AscPDF = root.AscPDF || {}; root.AscPDF.FormScriptAF = factory(); }
}(typeof self !== 'undefined' ? self : this, function () {
	'use strict';

	// Argument types of each AF* function, from the signatures in
	// apiFunctions.js. Some arguments reach the editor UI as they are:
	// AFRange_Validate's bounds and the date/time formats and masks are put into
	// the warning info that the validate/format error alerts display. So a
	// script controls only values of the expected type:
	//   num   - a finite number, or a string holding one
	//   dec   - a num of at most MAX_DECIMALS: a count of decimal places,
	//           which the number formats repeat as that many '0' characters
	//   flag  - a boolean, or a number used as one (0 / 1)
	//   text  - a short format string (currency, date format, mask) without
	//           markup or quote characters
	//   nort  - num or text (AFDate_Format takes a format index or a string)
	//   calc  - one of the AFSimple_Calculate operations
	//   names - an array of field names
	// A missing or null argument is allowed (the function sees undefined/null,
	// as before); extra arguments and any other value reject the call.
	var AF_ARGS = {
		'AFNumber_Format':       ['dec', 'num', 'num', 'num', 'text', 'flag'],
		'AFNumber_Keystroke':    ['dec', 'num', 'num', 'num', 'text', 'flag'],
		'AFPercent_Format':      ['dec', 'num'],
		'AFPercent_Keystroke':   ['dec', 'num'],
		'AFDate_Format':         ['nort'],
		'AFDate_Keystroke':      ['nort'],
		'AFDate_FormatEx':       ['text'],
		'AFDate_KeystrokeEx':    ['text'],
		'AFTime_Format':         ['num'],
		'AFTime_Keystroke':      ['num'],
		'AFTime_FormatEx':       ['text'],
		'AFTime_KeystrokeEx':    ['text'],
		'AFSpecial_Format':      ['num'],
		'AFSpecial_Keystroke':   ['num'],
		'AFSpecial_KeystrokeEx': ['text'],
		'AFSimple_Calculate':    ['calc', 'names'],
		'AFRange_Validate':      ['flag', 'num', 'flag', 'num']
	};
	var AF_NAMES = Object.keys(AF_ARGS);
	var CALC_OPS = ['SUM', 'PRD', 'AVG', 'MIN', 'MAX'];
	var MAX_SCRIPT_LENGTH = 4096;
	var MAX_ARRAY_DEPTH = 1;
	var MAX_TEXT_LENGTH = 256;
	// Excel's limit for decimal places in a number format
	var MAX_DECIMALS = 30;
	var MAX_NAMES = 256;
	var MAX_NAME_LENGTH = 65536;
	var NUMERIC_RE = /^\s*[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?\s*$/;
	var UNSAFE_TEXT_RE = /[<>&"'`\u0000-\u001f\u007f]/;

	function isAFName(sName) {
		return Object.prototype.hasOwnProperty.call(AF_ARGS, sName);
	}

	function isArgOfType(v, sType) {
		switch (sType) {
			case 'num':
				return (typeof v === 'number' && isFinite(v)) || (typeof v === 'string' && NUMERIC_RE.test(v));
			case 'dec':
				return isArgOfType(v, 'num') && Number(v) <= MAX_DECIMALS;
			case 'flag':
				return typeof v === 'boolean' || (typeof v === 'number' && isFinite(v));
			case 'text':
				return typeof v === 'string' && v.length <= MAX_TEXT_LENGTH && !UNSAFE_TEXT_RE.test(v);
			case 'nort':
				return isArgOfType(v, 'num') || isArgOfType(v, 'text');
			case 'calc':
				return typeof v === 'string' && CALC_OPS.indexOf(v) !== -1;
			case 'names':
				if (!Array.isArray(v) || v.length > MAX_NAMES)
					return false;
				for (var i = 0; i < v.length; i++) {
					if (typeof v[i] !== 'string' || v[i].length > MAX_NAME_LENGTH)
						return false;
				}
				return true;
		}
		return false;
	}

	// True if args is a valid argument list for the AF* function sName. Used for
	// parsed scripts here and for replayed Worker calls (formScriptHost.js).
	function checkArgs(sName, args) {
		if (!isAFName(sName) || !Array.isArray(args))
			return false;
		var aTypes = AF_ARGS[sName];
		if (args.length > aTypes.length)
			return false;
		for (var i = 0; i < args.length; i++) {
			if (args[i] != null && !isArgOfType(args[i], aTypes[i]))
				return false;
		}
		return true;
	}

	function Parser(sSrc) {
		this.src = sSrc;
		this.pos = 0;
	}
	Parser.prototype.fail = function () {
		throw new Error('not an AF script');
	};
	Parser.prototype.skipWs = function () {
		while (this.pos < this.src.length && /\s/.test(this.src[this.pos]))
			this.pos++;
	};
	Parser.prototype.peek = function () {
		this.skipWs();
		return this.src[this.pos];
	};
	Parser.prototype.expect = function (ch) {
		if (this.peek() !== ch)
			this.fail();
		this.pos++;
	};
	Parser.prototype.ident = function () {
		this.skipWs();
		var m = /^[A-Za-z_][A-Za-z0-9_]*/.exec(this.src.slice(this.pos));
		if (!m)
			this.fail();
		this.pos += m[0].length;
		return m[0];
	};
	Parser.prototype.string = function () {
		var quote = this.src[this.pos++];
		var out = '';
		while (this.pos < this.src.length) {
			var ch = this.src[this.pos++];
			if (ch === quote)
				return out;
			if (ch === '\n' || ch === '\r')
				this.fail();
			if (ch !== '\\') {
				out += ch;
				continue;
			}
			var esc = this.src[this.pos++];
			switch (esc) {
				case 'n': out += '\n'; break;
				case 't': out += '\t'; break;
				case 'r': out += '\r'; break;
				case '\\': case '"': case '\'': case '/': out += esc; break;
				default: this.fail();
			}
		}
		this.fail();
	};
	Parser.prototype.number = function () {
		var m = /^-?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?/.exec(this.src.slice(this.pos));
		if (!m)
			this.fail();
		this.pos += m[0].length;
		return Number(m[0]);
	};
	Parser.prototype.list = function (closeCh, nDepth) {
		var out = [];
		if (this.peek() === closeCh) {
			this.pos++;
			return out;
		}
		for (;;) {
			out.push(this.value(nDepth));
			var ch = this.peek();
			this.pos++;
			if (ch === closeCh)
				return out;
			if (ch !== ',')
				this.fail();
		}
	};
	Parser.prototype.value = function (nDepth) {
		var ch = this.peek();
		if (ch === '"' || ch === '\'')
			return this.string();
		if (ch === '-' || ch === '.' || (ch >= '0' && ch <= '9'))
			return this.number();
		if (ch === '[') {
			if (nDepth >= MAX_ARRAY_DEPTH)
				this.fail();
			this.pos++;
			return this.list(']', nDepth + 1);
		}
		var word = this.ident();
		if (word === 'true') return true;
		if (word === 'false') return false;
		if (word === 'null') return null;
		if (word === 'new' && this.ident() === 'Array' && nDepth < MAX_ARRAY_DEPTH) {
			this.expect('(');
			return this.list(')', nDepth + 1);
		}
		this.fail();
	};

	// Returns [{ fn, args }] for a pure AF* call sequence, or null.
	function parse(sScript) {
		if (typeof sScript !== 'string' || sScript.length > MAX_SCRIPT_LENGTH)
			return null;

		var p = new Parser(sScript);
		var aCalls = [];
		try {
			while (p.peek() !== undefined) {
				if (p.peek() === ';') {
					p.pos++;
					continue;
				}
				var sName = p.ident();
				if (!isAFName(sName))
					return null;
				p.expect('(');
				var aArgs = p.list(')', 0);
				if (!checkArgs(sName, aArgs))
					return null;
				aCalls.push({ fn: sName, args: aArgs });
			}
		}
		catch (e) {
			return null;
		}
		return aCalls.length ? aCalls : null;
	}

	return {
		parse: parse,
		isAFName: isAFName,
		checkArgs: checkArgs,
		AF_NAMES: AF_NAMES
	};
}));
