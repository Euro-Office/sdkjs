// SPDX-FileCopyrightText: Euro-Office contributors
// SPDX-License-Identifier: AGPL-3.0-only

$(function () {
	const LATIN = 0, LATIN_1 = 1, LATIN_EXT_A = 2, GREEK = 7, CYRILLIC = 9, HEBREW = 11, ARABIC = 13, DEVANAGARI = 15, SYMBOLS = 46, KHMER = 80, NON_PLANE_0 = 57, KANA = 49, CJK = 59, CUNEIFORM = 110;
	const CP_1252 = 0, CP_JAPANESE = 17, CP_SYMBOL = 31;

	function bits(list, words)
	{
		const result = new Array(words).fill(0);
		list.forEach(function (bit) { result[bit >> 5] |= 1 << (bit & 31); });
		return result;
	}
	function isSpecialized(ranges, codePages, name)
	{
		return AscFonts.isSpecializedFont(name || 'Font', bits(ranges, 4), bits(codePages || [], 2));
	}

	QUnit.module('Specialized fonts');

	QUnit.test('Latin fonts', function (assert) {
		assert.false(isSpecialized([LATIN, LATIN_1, LATIN_EXT_A, GREEK, CYRILLIC], [CP_1252]), 'Latin, Greek and Cyrillic');
		assert.false(isSpecialized([LATIN, LATIN_1], [CP_1252]), 'a small font with only the western letters');
		assert.false(isSpecialized([LATIN, LATIN_1, LATIN_EXT_A, HEBREW, ARABIC], [CP_1252]), 'a Latin font that covers Hebrew and Arabic too');
		assert.false(isSpecialized([LATIN, LATIN_1, LATIN_EXT_A, GREEK, DEVANAGARI, CJK], [CP_1252], 'Eczar'), 'a Latin font with a single Han character');
	});

	QUnit.test('fonts for other scripts', function (assert) {
		assert.true(isSpecialized([ARABIC]), 'Arabic only');
		assert.true(isSpecialized([LATIN, LATIN_1, DEVANAGARI], [CP_1252]), 'Devanagari with the basic Latin letters');
		assert.true(isSpecialized([LATIN, LATIN_1, CUNEIFORM], [CP_1252]), 'a script in the last range field');
		assert.true(isSpecialized([LATIN, LATIN_1, LATIN_EXT_A, CJK], [CP_1252, CP_JAPANESE]), 'CJK, also with all Latin letters');
		assert.true(isSpecialized([LATIN, LATIN_1, LATIN_EXT_A, KANA, CJK], [CP_1252]), 'CJK without its code page');
		assert.true(isSpecialized([LATIN, LATIN_1, CJK], [CP_1252]), 'Han characters with only the western letters');
		assert.true(isSpecialized([LATIN, LATIN_1, NON_PLANE_0], [CP_1252]), 'an ancient script, which has no bit of its own');
		assert.true(isSpecialized([], [CP_1252], 'Noto Sans Javanese'), 'a Noto family for one script that declares nothing');
		assert.true(isSpecialized([LATIN, LATIN_1, 31, 45], [CP_1252], 'Noto Sans Javanese'), 'a newer Noto file that declares Basic Latin and Latin-1 without the letters');
		assert.false(isSpecialized([LATIN, LATIN_1, LATIN_EXT_A], [CP_1252], 'Noto Sans Mono'), 'a Noto family for Latin');
	});

	QUnit.test('fonts for an uncommon script with all Latin letters', function (assert) {
		assert.true(isSpecialized([LATIN, LATIN_1, LATIN_EXT_A, GREEK, KHMER], [CP_1252]), 'Khmer');
		assert.false(isSpecialized([LATIN, LATIN_1, LATIN_EXT_A, GREEK, CYRILLIC, KHMER], [CP_1252]), 'a wide font with Cyrillic too');
		assert.false(isSpecialized([LATIN, LATIN_1, LATIN_EXT_A, DEVANAGARI], [CP_1252]), 'Devanagari is common in Latin families');
	});

	QUnit.test('fonts for formulas and emoji', function (assert) {
		assert.true(isSpecialized([LATIN, LATIN_1, LATIN_EXT_A], [CP_1252], 'Cambria Math'));
		assert.true(isSpecialized([NON_PLANE_0], [CP_1252], 'Noto Emoji'));
		assert.false(isSpecialized([LATIN, LATIN_1], [CP_1252], 'Mathilde'), 'only as a word of its own');
	});

	QUnit.test('symbol fonts and fonts without data are not left out', function (assert) {
		assert.false(isSpecialized([], []), 'no data');
		assert.false(isSpecialized([], [CP_SYMBOL]), 'symbol font');
		assert.false(isSpecialized([LATIN, LATIN_1, SYMBOLS, NON_PLANE_0], [CP_1252]), 'symbols above U+FFFF');
		const symbols2 = [LATIN, LATIN_1, 31, 34, 37, 38, 39, 40, 41, 45, SYMBOLS, 47, NON_PLANE_0, 69, 82, 99, 102, 109, 111, 119, 120, 122];
		assert.false(isSpecialized(symbols2, [CP_1252], 'Noto Sans Symbols2'), 'Tai Xuan Jing, ancient symbols and the Phaistos Disc are not scripts');
		assert.false(isSpecialized([LATIN, LATIN_1, LATIN_EXT_A, NON_PLANE_0], [CP_1252], 'Noto Sans'), 'Noto Sans itself');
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
		application.SpecializedFonts = null;

		assert.false(new AscFonts.CFont('Wide').asc_isSpecialized());
		assert.true(new AscFonts.CFont('Script').asc_isSpecialized());
		assert.false(new AscFonts.CFont('Unknown').asc_isSpecialized(), 'a font that is not in the list');
		const used = new AscFonts.CFont('Script');
		used.usedInDocument = true;
		assert.false(used.asc_isSpecialized(), 'used in the document');

		application.g_fontSelections.List = list;
		application.SpecializedFonts = null;
	});
});
