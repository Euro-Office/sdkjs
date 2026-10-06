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
 * (identifiers, member access, operators, comments, unknown functions) makes
 * parse() return null and the script is run in the sandbox Worker instead.
 */
(function (root, factory) {
	if (typeof module === 'object' && module.exports) module.exports = factory();
	else { root.AscPDF = root.AscPDF || {}; root.AscPDF.FormScriptAF = factory(); }
}(typeof self !== 'undefined' ? self : this, function () {
	'use strict';

	var AF_NAMES = [
		'AFNumber_Format', 'AFNumber_Keystroke',
		'AFPercent_Format', 'AFPercent_Keystroke',
		'AFDate_Format', 'AFDate_Keystroke', 'AFDate_FormatEx', 'AFDate_KeystrokeEx',
		'AFTime_Format', 'AFTime_Keystroke', 'AFTime_FormatEx', 'AFTime_KeystrokeEx',
		'AFSpecial_Format', 'AFSpecial_Keystroke', 'AFSpecial_KeystrokeEx',
		'AFSimple_Calculate', 'AFRange_Validate'
	];
	var MAX_SCRIPT_LENGTH = 4096;
	var MAX_ARRAY_DEPTH = 1;

	function isAFName(sName) {
		return AF_NAMES.indexOf(sName) !== -1;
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
				aCalls.push({ fn: sName, args: p.list(')', 0) });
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
		AF_NAMES: AF_NAMES
	};
}));
