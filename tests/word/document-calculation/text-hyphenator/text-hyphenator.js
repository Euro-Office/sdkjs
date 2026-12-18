/*
 * Copyright (C) Ascensio System SIA, 2009-2026
 *
 * This program is a free software product. You can redistribute it and/or
 * modify it under the terms of the GNU Affero General Public License (AGPL)
 * version 3 as published by the Free Software Foundation, together with the
 * additional terms provided in the LICENSE file.
 *
 * This program is distributed WITHOUT ANY WARRANTY; without even the implied
 * warranty of MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE. For
 * details, see the GNU AGPL at: https://www.gnu.org/licenses/agpl-3.0.html
 *
 * You can contact Ascensio System SIA by email at info@onlyoffice.com
 * or by postal mail at 20A-6 Ernesta Birznieka-Upisha Street, Riga,
 * LV-1050, Latvia, European Union.
 *
 * The interactive user interfaces in modified versions of the Program
 * are required to display Appropriate Legal Notices in accordance with
 * Section 5 of the GNU AGPL version 3.
 *
 * No trademark rights are granted under this License.
 *
 * All non-code elements of the Product, including illustrations,
 * icon sets, and technical writing content, are licensed under the
 * Creative Commons Attribution-ShareAlike 4.0 International License:
 * https://creativecommons.org/licenses/by-sa/4.0/legalcode
 *
 * This license applies only to such non-code elements and does not
 * modify or replace the licensing terms applicable to the Program's
 * source code, which remains licensed under the GNU Affero General
 * Public License v3.
 *
 * SPDX-License-Identifier: AGPL-3.0-only
 */

/*
 * SPDX-FileCopyrightText: Euro-Office contributors
 * Modified by Euro-Office contributors, see MODIFICATIONS.txt
 */

"use strict";

$(function ()
{
	const charWidth = AscTest.CharWidth * AscTest.FontSize;
	
	let dc = new AscWord.DocumentContent();
	dc.ClearContent(false);
	
	let para = new AscWord.Paragraph();
	dc.AddToContent(0, para);
	
	let run = new AscWord.Run();
	para.AddToContent(0, run);
	
	function recalculate(width)
	{
		dc.Reset(0, 0, width, 10000);
		dc.Recalculate_Page(0, true);
	}
	
	function setText(text)
	{
		run.ClearContent();
		run.AddText(text);
	}
	
	/**
	 * @constructor
	 */
	function DocumentSettingsFake()
	{
		this.autoHyphenation   = false;
		this.hyphenateCaps     = true;
		this.hyphenLimit       = 0;
		this.hyphenationZone   = 0;
		this.compatibilityMode = AscCommon.document_compatibility_mode_Word12;
	}
	DocumentSettingsFake.prototype.getCompatibilityMode = function()
	{
		return this.compatibilityMode;
	};
	DocumentSettingsFake.prototype.getHyphenationZone = function()
	{
		return this.hyphenationZone;
	};
	DocumentSettingsFake.prototype.isAutoHyphenation = function()
	{
		return this.autoHyphenation;
	};
	DocumentSettingsFake.prototype.isHyphenateCaps = function()
	{
		return this.hyphenateCaps;
	};
	DocumentSettingsFake.prototype.getConsecutiveHyphenLimit = function()
	{
		return this.hyphenLimit;
	};
	
	let settings        = new DocumentSettingsFake();
	let condensedSpaces = false;
	
	AscWord.ParagraphRecalculationWrapState.prototype.getDocumentSettings = function()
	{
		return settings;
	};
	AscWord.Paragraph.prototype.isAutoHyphenation = function()
	{
		return settings.isAutoHyphenation();
	};
	AscWord.TextHyphenator.prototype.isHyphenateCaps = function()
	{
		return settings.isHyphenateCaps();
	};
	AscWord.Paragraph.prototype.IsCondensedSpaces = function()
	{
		return condensedSpaces;
	};
	
	function setAutoHyphenation(isAuto)
	{
		settings.autoHyphenation = isAuto;
	}
	function setHyphenateCaps(isHyphenate)
	{
		settings.hyphenateCaps = isHyphenate;
	}
	function setHyphenLimit(limit)
	{
		settings.hyphenLimit = limit;
	}
	function setHyphenationZone(zone)
	{
		settings.hyphenationZone = AscCommon.MMToTwips(zone);
	}
	function setCondensedSpaces(isCondensed)
	{
		condensedSpaces = isCondensed;
	}
	function setCompatibilityMode(mode)
	{
		settings.compatibilityMode = mode;
	}
	
	function checkLines(assert, isAutoHyphenation, contentWidth, textLines)
	{
		setAutoHyphenation(isAutoHyphenation);
		recalculate(contentWidth);
		
		assert.strictEqual(para.GetLinesCount(), textLines.length, "Check lines count " + textLines.length);
		
		for (let line = 0, lineBreakPos = 0; line < textLines.length; ++line)
		{
			lineBreakPos += textLines[line].length;
			
			let lineText = textLines[line];
			if (textLines[line].length && "-" === textLines[line].charAt(textLines[line].length - 1))
			{
				--lineBreakPos;
				checkAutoHyphenAfter(assert, lineBreakPos - 1, true);
				lineText = textLines[line].substr(0, textLines[line].length - 1);
			}
			else
			{
				checkAutoHyphenAfter(assert, lineBreakPos - 1, false);
			}
			
			assert.strictEqual(para.GetTextOnLine(line), lineText, "Text on line " + line + " '" + textLines[line] + "'");
		}
	}
	
	function checkAutoHyphenAfter(assert, itemPos, isHyphen, _run)
	{
		let __run = _run ? _run : run;
		let runItem = __run.GetElement(itemPos);
		if (!runItem.IsText())
			assert.strictEqual(false, isHyphen, "Check auto hyphen after symbol");
		else
			assert.strictEqual(runItem.IsTemporaryHyphenAfter(), isHyphen, "Check auto hyphen after symbol");
	}
	
	QUnit.module("Text hyphenation",
	{
		beforeEach : function ()
		{
			setAutoHyphenation(false);
			setHyphenateCaps(true);
			setHyphenLimit(0);
			setCompatibilityMode(AscCommon.document_compatibility_mode_Word12);
		}
	});
	
	QUnit.test("Test: \"Test regular line break cases\"", function (assert)
	{
		setText("abcd abcd aaabbb");
		checkLines(assert, false, charWidth * 8.5, [
			"abcd ",
			"abcd ",
			"aaabbb"
		]);
		checkLines(assert, true, charWidth * 8.5, [
			"abcd ab-",
			"cd aaa-",
			"bbb"
		]);
		// The hyphenation hyphen is not removed
		checkLines(assert, true, charWidth * 7.5, [
			"abcd ",
			"abcd ",
			"aaabbb"
		]);
		
		// Hyphenation at the first letter
		setText("abbb");
		checkLines(assert, false, charWidth * 3.5, [
			"abb",
			"b",
		]);
		checkLines(assert, true, charWidth * 3.5, [
			"a-",
			"bbb",
		]);
		
		setText("aabbbcccdddd");
		checkLines(assert, false, charWidth * 3.5, [
			"aab",
			"bbc",
			"ccd",
			"ddd"
		]);
		checkLines(assert, true, charWidth * 3.5, [
			"aa-",
			"bbb",
			"ccc",
			"ddd",
			"d"
		]);
	});
	
	QUnit.test("Test: \"Test edge cases\"", function (assert)
	{
		setText("aaaa zz½www bbbb");
		checkLines(assert, false, charWidth * 7.5, [
			"aaaa ",
			"zz½www ",
			"bbbb"
		]);
		checkLines(assert, true, charWidth * 7.5, [
			"aaaa ",
			"zz½www ",
			"bbbb"
		]);
		checkLines(assert, true, charWidth * 8.5, [
			"aaaa zz-",
			"½www bbbb"
		]);

		// The hyphenation goes after the second z character, and the character following it is narrower than
		// the hyphen size that we draw during hyphenation
		setText("zz½www");
		checkLines(assert, false, charWidth * 2.75, [
			"zz½",
			"ww",
			"w"
		]);
		checkLines(assert, true, charWidth * 3.25, [
			"zz-",
			"½ww",
			"w"
		]);
		checkLines(assert, true, charWidth * 2.75, [
			"zz½",
			"ww",
			"w"
		]);
		checkLines(assert, true, charWidth * 2.25, [
			"zz",
			"½w",
			"ww"
		]);
		
		// A special situation when the hyphenation mark is not removed during left alignment, but during
		// justified alignment the hyphenation starts to be removed
		setCondensedSpaces(true);
		setText("a b c d aabbb");
		checkLines(assert, true, charWidth * 10.5, [
			"a b c d aa-",
			"bbb"
		]);
		setCondensedSpaces(false);
		
		// TODO: Handle the case when a word is hyphenated in two (or more) places and the next hyphenation place
		//       must be counted from the last hyphenation place, not from the start of the word
		
		// TODO: The case when one long word is split by hyphenations and moves entirely to the next page
		//       because of this
	});
	
	QUnit.test("Test: \"Test DoNotHyphenateCaps parameter\"", function (assert)
	{
		setText("abcde AAABBB aaabbb");
		
		checkLines(assert, false, charWidth * 11.5, [
			"abcde ",
			"AAABBB ",
			"aaabbb"
		]);
		
		setHyphenateCaps(true);
		checkLines(assert, true, charWidth * 11.5, [
			"abcde AAA-",
			"BBB aaabbb"
		]);
		
		setHyphenateCaps(false);
		checkLines(assert, true, charWidth * 11.5, [
			"abcde ",
			"AAABBB aaa-",
			"bbb"]
		);
	});
	
	QUnit.test("Test: \"Test ConsecutiveHyphenLimit parameter for different words\"", function (assert)
	{
		setText("abcd aabbb ABBBB abbb AABBB abbbb aabbbb abcd");
		
		checkLines(assert, false, charWidth * 8.5, [
			"abcd ",
			"aabbb ",
			"ABBBB ",
			"abbb ",
			"AABBB ",
			"abbbb ",
			"aabbbb ",
			"abcd"
		]);
		
		checkLines(assert, true, charWidth * 8.5, [
			"abcd aa-",
			"bbb A-",
			"BBBB a-",
			"bbb AA-",
			"BBB a-",
			"bbbb aa-",
			"bbbb ab-",
			"cd"
		]);
		
		setHyphenLimit(1);
		checkLines(assert, true, charWidth * 8.5, [
			"abcd aa-",
			"bbb ",
			"ABBBB a-",
			"bbb ",
			"AABBB a-",
			"bbbb ",
			"aabbbb ",
			"abcd"
		]);
		
		setHyphenLimit(2);
		checkLines(assert, true, charWidth * 8.5, [
			"abcd aa-",
			"bbb A-",
			"BBBB ",
			"abbb AA-",
			"BBB a-",
			"bbbb ",
			"aabbbb ",
			"abcd"
		])
		
		setHyphenLimit(3);
		checkLines(assert, true, charWidth * 8.5, [
			"abcd aa-",
			"bbb A-",
			"BBBB a-",
			"bbb ",
			"AABBB a-",
			"bbbb aa-",
			"bbbb ab-",
			"cd"
		]);
	});
	
	QUnit.test("Test: \"Test ConsecutiveHyphenLimit parameter for single word\"", function(assert)
	{
		setText("aabbbcccdddd");
		
		checkLines(assert, false, charWidth * 4.5, [
			"aabb",
			"bccc",
			"dddd"
		]);
		
		checkLines(assert, true, charWidth * 4.5, [
			"aa-",
			"bbb-",
			"ccc-",
			"dddd"
		]);
		
		// In this example it is important that ccdddd is also hyphenated after the second character
		setHyphenLimit(1);
		checkLines(assert, true, charWidth * 4.5, [
			"aa-",
			"bbbc",
			"cc-",
			"dddd"
		]);
		
		setHyphenLimit(2);
		checkLines(assert, true, charWidth * 4.5, [
			"aa-",
			"bbb-",
			"cccd",
			"ddd"
		]);
		
	});
	
	QUnit.test("Test: \"Test HyphenationZone parameter\"", function(assert)
	{
		// HyphenationZone does not work on a long word that is alone on a line (checked on MS2019)
		setText("aabbbcccdddd");
		
		setHyphenationZone(2.5 * charWidth);
		checkLines(assert, true, charWidth * 4.5, [
			"aa-",
			"bbb-",
			"ccc-",
			"dddd"
		]);
		
		setHyphenationZone(4.5 * charWidth);
		checkLines(assert, true, charWidth * 4.5, [
			"aa-",
			"bbb-",
			"ccc-",
			"dddd"
		]);
		
		setText("a aabbbcccdddd");
		setHyphenationZone(2.5 * charWidth);
		checkLines(assert, true, charWidth * 5.5, [
			"a aa-",
			"bbb-",
			"ccc-",
			"dddd"
		]);
		
		setHyphenationZone(4.5 * charWidth);
		checkLines(assert, true, charWidth * 5.5, [
			"a ",
			"aa-",
			"bbb-",
			"ccc-",
			"dddd"
		]);
		
		setText("abcd aabbb ABBBB abbbb ABB abbbb aabbbb abcd");
		
		setHyphenationZone(1.5 * charWidth);
		checkLines(assert, true, charWidth * 8.5, [
			"abcd aa-",
			"bbb A-",
			"BBBB a-",
			"bbbb ABB ",
			"abbbb ",
			"aabbbb ",
			"abcd"
		]);
		
		setHyphenationZone(4 * charWidth);
		checkLines(assert, true, charWidth * 8.5, [
			"abcd ",
			"aabbb ",
			"ABBBB ",
			"abbbb ",
			"ABB a-",
			"bbbb ",
			"aabbbb ",
			"abcd"
		]);
		
		// Do it as in MSWord (checked in the 2019 version)
		// HyphenationZone is calculated starting from the left margin, not from the left edge of the paragraph, but the
		// current offset relative to the left edge of the paragraph is added
		para.SetParagraphIndent({Left : 10 * charWidth, FirstLine : 0});
		setHyphenationZone(4 * charWidth);
		checkLines(assert, true, charWidth * 18.5, [
			"abcd aa-",
			"bbb A-",
			"BBBB a-",
			"bbbb ABB ",
			"abbbb ",
			"aabbbb ",
			"abcd"
		]);
		
		para.SetParagraphIndent({Left : 0, FirstLine : 0});
		
		// TODO: Implement this case
		// Check that the HyphenationZone calculation goes from the start of the word, not from the place of the first break
		// setText("abcd aabbbcccdddd");
		//
		// setHyphenationZone(6 * charWidth);
		// checkLines(assert, true, charWidth * 15.5, [
		// 	"abcd aabbbccc-",
		// 	"dddd"
		// ]);
		//
		// setHyphenationZone(9 * charWidth);
		// checkLines(assert, true, charWidth * 15.5, [
		// 	"abcd aabbbccc-",
		// 	"dddd"
		// ]);
		//
		// setHyphenationZone(12 * charWidth);
		// checkLines(assert, true, charWidth * 15.5, [
		// 	"abcd ",
		// 	"aabbbcccdddd"
		// ]);
		
		
		// Starting with version 15, the hyphenationZone parameter is not taken into account, and it is always assumed to
		// be equal to the standard value
		setText("abcd aaaaabbb");
		setHyphenationZone(7.5 * charWidth);
		
		setCompatibilityMode(AscCommon.document_compatibility_mode_Word15);
		
		checkLines(assert, true, charWidth * 12.5, [
			"abcd aaaaa-",
			"bbb",
		]);
		
		setCompatibilityMode(AscCommon.document_compatibility_mode_Word12);
		
		checkLines(assert, true, charWidth * 12.5, [
			"abcd ",
			"aaaaabbb",
		]);
		
	});
	
});
