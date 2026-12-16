// SPDX-FileCopyrightText: Euro-Office contributors
// SPDX-License-Identifier: AGPL-3.0-only

$(function () {
	const LATIN = 0, LATIN_1 = 1, LATIN_EXT_A = 2, GREEK = 7, CYRILLIC = 9, HEBREW = 11, ARABIC = 13, DEVANAGARI = 15, SYMBOLS = 46, NON_PLANE_0 = 57, CJK = 59, CUNEIFORM = 110;
	const CP_1252 = 0, CP_JAPANESE = 17, CP_SYMBOL = 31;

	function bits(list, words)
	{
		const result = new Array(words).fill(0);
		list.forEach(function (bit) { result[bit >> 5] |= 1 << (bit & 31); });
		return result;
	}
	function isOther(ranges, codePages, name)
	{
		return AscFonts.isOtherScriptFont(name || 'Font', bits(ranges, 4), bits(codePages || [], 2));
	}

	QUnit.module('Fonts made for another script');

	QUnit.test('Latin fonts', function (assert) {
		assert.false(isOther([LATIN, LATIN_1, LATIN_EXT_A, GREEK, CYRILLIC], [CP_1252]), 'Latin, Greek and Cyrillic');
		assert.false(isOther([LATIN, LATIN_1], [CP_1252]), 'a small font with only the western letters');
		assert.false(isOther([LATIN, LATIN_1, LATIN_EXT_A, HEBREW, ARABIC], [CP_1252]), 'a Latin font that covers Hebrew and Arabic too');
	});

	QUnit.test('fonts for other scripts', function (assert) {
		assert.true(isOther([ARABIC]), 'Arabic only');
		assert.true(isOther([LATIN, LATIN_1, DEVANAGARI], [CP_1252]), 'Devanagari with the basic Latin letters');
		assert.true(isOther([LATIN, LATIN_1, CUNEIFORM], [CP_1252]), 'a script in the last range field');
		assert.true(isOther([LATIN, LATIN_1, LATIN_EXT_A, CJK], [CP_1252, CP_JAPANESE]), 'CJK, also with all Latin letters');
		assert.true(isOther([LATIN, LATIN_1, NON_PLANE_0], [CP_1252]), 'an ancient script, which has no bit of its own');
		assert.true(isOther([], [CP_1252], 'Noto Sans Javanese'), 'a Noto family for one script that declares nothing');
	});

	QUnit.test('symbol fonts and fonts without data are not left out', function (assert) {
		assert.false(isOther([], []), 'no data');
		assert.false(isOther([], [CP_SYMBOL]), 'symbol font');
		assert.false(isOther([LATIN, LATIN_1, SYMBOLS, NON_PLANE_0], [CP_1252]), 'symbols above U+FFFF');
		assert.false(isOther([NON_PLANE_0], [CP_1252], 'Noto Emoji'), 'emoji font');
		assert.false(isOther([LATIN, LATIN_1, LATIN_EXT_A, NON_PLANE_0], [CP_1252], 'Noto Sans'), 'Noto Sans itself');
	});

	QUnit.test('the faces of a family count together, and used fonts are kept', function (assert) {
		const application = AscFonts.g_fontApplication;
		const list = application.g_fontSelections.List;
		const face = function (name, ranges) {
			const value = bits(ranges, 4);
			return { m_wsFontName : name, m_ulUnicodeRange1 : value[0], m_ulUnicodeRange2 : value[1], m_ulUnicodeRange3 : value[2], m_ulUnicodeRange4 : value[3],
				m_ulCodePageRange1 : 1, m_ulCodePageRange2 : 0 };
		};
		application.g_fontSelections.List = [face('Wide', [LATIN, LATIN_1, HEBREW]), face('Wide', [LATIN, LATIN_1, LATIN_EXT_A]), face('Script', [DEVANAGARI])];
		application.OtherScriptFonts = null;

		assert.false(new AscFonts.CFont('Wide').asc_isOtherScript());
		assert.true(new AscFonts.CFont('Script').asc_isOtherScript());
		assert.false(new AscFonts.CFont('Unknown').asc_isOtherScript(), 'a font that is not in the list');
		const used = new AscFonts.CFont('Script');
		used.usedInDocument = true;
		assert.false(used.asc_isOtherScript(), 'used in the document');

		application.g_fontSelections.List = list;
		application.OtherScriptFonts = null;
	});
});
