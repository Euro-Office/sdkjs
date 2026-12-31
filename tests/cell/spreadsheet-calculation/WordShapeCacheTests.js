/*
 * SPDX-FileCopyrightText: Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

// Cell text measuring caches shaped words. HarfBuzz and the font lookups are stubbed with fake fonts:
// clusters ("fi" ligature, combining marks) get a grapheme and width per font file and style, and RTL
// runs come back reversed. Results are compared with the shaping code from before the cache.
$(function () {
	const cache = AscCommonExcel.wordShapeCache;

	// Fake fonts: which code points each one has
	const coverage = {
		Arial: function (u) { return u < 0x590; },
		Times: function (u) { return u < 0x370; },
		Hebrew: function (u) { return u >= 0x590 && u < 0x600; },
		Marks: function (u) { return u === 0x20 || (u >= 0x300 && u < 0x370); }
	};
	const fontFiles = {};
	function fontFile(name) {
		return fontFiles[name] || (fontFiles[name] = {
			name: name,
			m_pFaceInfo: {family_name: name},
			GetGIDByUnicode: function (u) { return coverage[name](u) ? 1 : 0; }
		});
	}
	function isMark(u) {
		return u >= 0x300 && u < 0x370;
	}

	let hbString = [];
	let currentFont = fontFile("Arial");
	let graphemeIds = new Map();
	let shapeCalls = 0;

	function fakeShapeString(shaper, fontId, style, file, features, script, direction) {
		shapeCalls++;
		let clusters = [];
		hbString.forEach(function (u) {
			let last = clusters[clusters.length - 1];
			if (last && (isMark(u) || (u === 0x69 && last[last.length - 1] === 0x66))) {
				last.push(u);
			} else {
				clusters.push([u]);
			}
		});
		if (direction === AscFonts.HB_DIRECTION.HB_DIRECTION_RTL) {
			clusters.reverse();
		}
		clusters.forEach(function (cluster) {
			let id = file.name + "|" + style + "|" + cluster.join(",");
			if (!graphemeIds.has(id)) {
				graphemeIds.set(id, graphemeIds.size + 1);
			}
			let width = 0.3 + cluster.reduce(function (sum, u) { return sum + u % 13; }, 0) * 0.07
				+ file.name.length * 0.01 + style * 0.05;
			shaper.FlushGrapheme(graphemeIds.get(id), width, cluster.length, cluster.length > 1);
		});
	}

	// cell text shaping as it was before the cache
	function uncachedShapeFragment(chars, font, stringRenderer, beginIndex) {
		this.font = font;
		this.stringRenderer = stringRenderer;
		this.StartString();
		for (let i = 0; i < chars.length; ++i) {
			let char = chars[i];
			let isNL = stringRenderer.codesHypNL[char];
			let isSP = !isNL ? stringRenderer.codesHypSp[char] : false;
			if (isNL) {
				this.FlushWord();
				this.private_HandleItem({idx: beginIndex + i, char: char}, AscFonts.NO_GRAPHEME, 0);
			} else {
				if (isSP) {
					this.FlushWord();
				}
				this.AppendToString({idx: beginIndex + i, char: char});
			}
		}
		this.FlushWord();
	}

	function makeFont(name, size, bold, italic) {
		return {
			getName: function () { return name; },
			getSize: function () { return size; },
			getBold: function () { return bold; },
			getItalic: function () { return italic; }
		};
	}

	function measure(text, font, ppi, uncached) {
		let sr = new AscCommonExcel.StringRender({getPPIY: function () { return ppi; }});
		if (uncached) {
			sr.fragmentShaper.shapeFragment = uncachedShapeFragment;
		}
		sr.fragmentShaper.shapeFragment(Array.from(text, function (c) { return c.codePointAt(0); }), font, sr, 0);
		return {
			widths: sr.charWidths.slice(),
			graphemes: sr.charProps.map(function (p) { return p.grapheme; }),
			chars: sr.chars.slice()
		};
	}

	let saved = [];
	function stub(obj, name, fn) {
		saved.push([obj, name, obj[name]]);
		obj[name] = fn;
	}

	QUnit.module("Word shape cache", {
		beforeEach: function () {
			shapeCalls = 0;
			stub(AscFonts, "HB_StartString", function () { hbString.length = 0; });
			stub(AscFonts, "HB_AppendToString", function (u) { hbString.push(u); });
			stub(AscFonts, "HB_EndString", function () {});
			stub(AscFonts, "HB_ShapeString", fakeShapeString);
			let measurer = AscCommon.g_oTextMeasurer;
			stub(measurer, "SetFontInternal", function (name) { currentFont = fontFile(name); });
			stub(measurer, "CheckUnicodeInCurrentFont", function (u) { return coverage[currentFont.name](u); });
			stub(measurer, "GetCurrentFont", function () { return currentFont; });
			stub(measurer, "GetFontBySymbol", function (u, preferred, forcePreferred) {
				let font = preferred && forcePreferred ? preferred : currentFont;
				if (!font.GetGIDByUnicode(u)) {
					if (preferred && preferred.GetGIDByUnicode(u)) {
						font = preferred;
					} else {
						let name = ["Arial", "Hebrew"].find(function (n) { return coverage[n](u); });
						font = name ? fontFile(name) : font;
					}
				}
				return {Font: font, CodePoint: u};
			});
			stub(AscCommon.FontNameMap, "GetId", function () { return 0; });
			cache.clear();
		},
		afterEach: function () {
			while (saved.length) {
				let s = saved.pop();
				s[0][s[1]] = s[2];
			}
			cache.maxSize = 500000;
			cache.clear();
		}
	});

	QUnit.test("cached words measure the same as uncached shaping", function (assert) {
		const texts = [
			"fine office fi",
			"hello  world\nhello world ",
			"cafe\u0301 a \u0301b",
			"\u05E9\u05DC\u05D5\u05DD \u05E2\u05D5\u05DC\u05DD",
			// in Marks, the cached Hebrew word leaves a font substitution that makes the mark after the
			// newline go with "b" into Arial
			"\u05D0\n\u0301b"
		];
		const fonts = [makeFont("Times", 9, false, false), makeFont("Times", 9, true, false), makeFont("Times", 14, false, false),
			makeFont("Arial", 11, false, true), makeFont("Marks", 10, false, false)];
		const ppis = [96, 144];

		// the second pass reads every word from the cache filled by the first
		for (let pass = 0; pass < 2; pass++) {
			texts.forEach(function (text) {
				fonts.forEach(function (font) {
					ppis.forEach(function (ppi) {
						let expected = measure(text, font, ppi, true);
						let actual = measure(text, font, ppi, false);
						assert.deepEqual(actual, expected, "pass " + pass + ", " + font.getName() + " " + font.getSize() + (font.getBold() ? " bold" : "")
							+ " at " + ppi + " PPI: " + JSON.stringify(text));
					});
				});
			});
		}
	});

	QUnit.test("a repeated word does not call HarfBuzz again", function (assert) {
		let font = makeFont("Arial", 11, false, false);
		let first = measure("hello world\nhello  world", font, 96);
		let calls = shapeCalls;
		assert.ok(calls > 0, "first pass calls HarfBuzz");
		let second = measure("hello world\nhello  world", font, 96);
		assert.strictEqual(shapeCalls, calls, "second pass does not");
		assert.deepEqual(second, first, "same result");

		measure("\u0301b", font, 96);
		calls = shapeCalls;
		measure("\u0301b", font, 96);
		assert.ok(shapeCalls > calls, "a word starting with a combining mark is shaped every time");
	});

	QUnit.test("the cache is cleared when it would exceed its size", function (assert) {
		let font = makeFont("Arial", 11, false, false);
		cache.maxSize = 25;
		measure("abcdef ghijk", font, 96);
		assert.strictEqual(cache.map.size, 1, "adding ' ghijk' (6 + 8) cleared 'abcdef' (6 + 8) first");
		assert.strictEqual(cache.size, 14, "an entry counts its code points plus 8");

		let long = measure("abcdefghijklmnopqr", font, 96);
		assert.strictEqual(cache.map.size, 1, "a word over the size is not cached");
		assert.deepEqual(long, measure("abcdefghijklmnopqr", font, 96, true), "and is still measured");
	});

	QUnit.test("the cache is cleared when fonts finish loading", function (assert) {
		let font = makeFont("Arial", 11, false, false);
		let api = {sync_EndAction: function () {}, asyncMethodCallback: function () {}};

		measure("hello", font, 96);
		Asc.spreadsheet_api.prototype.asyncFontsDocumentEndLoaded.call(api);
		assert.strictEqual(cache.map.size, 0, "cleared after document fonts loaded");
		assert.strictEqual(cache.size, 0, "size reset");

		measure("hello", font, 96);
		Asc.spreadsheet_api.prototype.asyncFontEndLoaded.call(api);
		assert.strictEqual(cache.map.size, 0, "cleared after a single font loaded");
	});
});
