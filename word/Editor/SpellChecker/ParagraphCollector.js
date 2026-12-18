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

(function(window)
{
	const NON_LETTER_SYMBOLS = [];
	NON_LETTER_SYMBOLS[0x00A0] = 1;
	NON_LETTER_SYMBOLS[0x00AE] = 1;
	
	// Emoji, skin tone modifiers, flag halves, flag tags, variation selectors and the keycap mark are
	// never spelled. ZWJ stays a letter: Indic words use it.
	// Extended_Pictographic, Emoji_Modifier and Regional_Indicator of Unicode 17 as explicit ranges instead of
	// \p{...}: the doctrenderer V8 is built without ICU and rejects \p{...}, which breaks loading the whole bundle
	const EMOJI = new RegExp("^[" +
		"\\u00A9\\u00AE\\u203C\\u2049\\u2122\\u2139\\u2194-\\u2199\\u21A9-\\u21AA\\u231A-\\u231B\\u2328\\u23CF" +
		"\\u23E9-\\u23F3\\u23F8-\\u23FA\\u24C2\\u25AA-\\u25AB\\u25B6\\u25C0\\u25FB-\\u25FE\\u2600-\\u2604\\u260E" +
		"\\u2611\\u2614-\\u2615\\u2618\\u261D\\u2620\\u2622-\\u2623\\u2626\\u262A\\u262E-\\u262F\\u2638-\\u263A" +
		"\\u2640\\u2642\\u2648-\\u2653\\u265F-\\u2660\\u2663\\u2665-\\u2666\\u2668\\u267B\\u267E-\\u267F" +
		"\\u2692-\\u2697\\u2699\\u269B-\\u269C\\u26A0-\\u26A1\\u26A7\\u26AA-\\u26AB\\u26B0-\\u26B1\\u26BD-\\u26BE" +
		"\\u26C4-\\u26C5\\u26C8\\u26CE-\\u26CF\\u26D1\\u26D3-\\u26D4\\u26E9-\\u26EA\\u26F0-\\u26F5\\u26F7-\\u26FA" +
		"\\u26FD\\u2702\\u2705\\u2708-\\u270D\\u270F\\u2712\\u2714\\u2716\\u271D\\u2721\\u2728\\u2733-\\u2734" +
		"\\u2744\\u2747\\u274C\\u274E\\u2753-\\u2755\\u2757\\u2763-\\u2764\\u2795-\\u2797\\u27A1\\u27B0\\u27BF" +
		"\\u2934-\\u2935\\u2B05-\\u2B07\\u2B1B-\\u2B1C\\u2B50\\u2B55\\u3030\\u303D\\u3297\\u3299\\u{1F004}" +
		"\\u{1F02C}-\\u{1F02F}\\u{1F094}-\\u{1F09F}\\u{1F0AF}-\\u{1F0B0}\\u{1F0C0}\\u{1F0CF}-\\u{1F0D0}" +
		"\\u{1F0F6}-\\u{1F0FF}\\u{1F170}-\\u{1F171}\\u{1F17E}-\\u{1F17F}\\u{1F18E}\\u{1F191}-\\u{1F19A}" +
		"\\u{1F1AE}-\\u{1F1FF}\\u{1F201}-\\u{1F20F}\\u{1F21A}\\u{1F22F}\\u{1F232}-\\u{1F23A}\\u{1F23C}-\\u{1F23F}" +
		"\\u{1F249}-\\u{1F25F}\\u{1F266}-\\u{1F321}\\u{1F324}-\\u{1F393}\\u{1F396}-\\u{1F397}" +
		"\\u{1F399}-\\u{1F39B}\\u{1F39E}-\\u{1F3F0}\\u{1F3F3}-\\u{1F3F5}\\u{1F3F7}-\\u{1F4FD}" +
		"\\u{1F4FF}-\\u{1F53D}\\u{1F549}-\\u{1F54E}\\u{1F550}-\\u{1F567}\\u{1F56F}-\\u{1F570}" +
		"\\u{1F573}-\\u{1F57A}\\u{1F587}\\u{1F58A}-\\u{1F58D}\\u{1F590}\\u{1F595}-\\u{1F596}\\u{1F5A4}-\\u{1F5A5}" +
		"\\u{1F5A8}\\u{1F5B1}-\\u{1F5B2}\\u{1F5BC}\\u{1F5C2}-\\u{1F5C4}\\u{1F5D1}-\\u{1F5D3}\\u{1F5DC}-\\u{1F5DE}" +
		"\\u{1F5E1}\\u{1F5E3}\\u{1F5E8}\\u{1F5EF}\\u{1F5F3}\\u{1F5FA}-\\u{1F64F}\\u{1F680}-\\u{1F6C5}" +
		"\\u{1F6CB}-\\u{1F6D2}\\u{1F6D5}-\\u{1F6E5}\\u{1F6E9}\\u{1F6EB}-\\u{1F6F0}\\u{1F6F3}-\\u{1F6FF}" +
		"\\u{1F7DA}-\\u{1F7FF}\\u{1F80C}-\\u{1F80F}\\u{1F848}-\\u{1F84F}\\u{1F85A}-\\u{1F85F}" +
		"\\u{1F888}-\\u{1F88F}\\u{1F8AE}-\\u{1F8AF}\\u{1F8BC}-\\u{1F8BF}\\u{1F8C2}-\\u{1F8CF}" +
		"\\u{1F8D9}-\\u{1F8FF}\\u{1F90C}-\\u{1F93A}\\u{1F93C}-\\u{1F945}\\u{1F947}-\\u{1F9FF}" +
		"\\u{1FA58}-\\u{1FA5F}\\u{1FA6E}-\\u{1FAFF}\\u{1FC00}-\\u{1FFFD}" +
		"\\u{E0020}-\\u{E007F}\\u{FE0E}\\u{FE0F}\\u{20E3}]$", "u");
	
	function isNonLetter(code)
	{
		if (0x2070 <= code && code <= 0x209F)
			return true;
		
		return !!NON_LETTER_SYMBOLS[code] || (code >= 0x00A9 && EMOJI.test(String.fromCodePoint(code)));
	}
	

	const CHECKED_LIMIT = 2000;
	
	// If the values match, it means the apostrophe is turned the right way; if not, the value holds the apostrophe in the needed direction
	const APOSTROPHES = {
		0x0027 : 0x0027,
		0x02BC : 0x02BC,
		0x02BD : 0x02BC,
		0x2018 : 0x2019,
		0x2019 : 0x2019
	};
	
	function isCorrectApostrophe(codePoint)
	{
		return APOSTROPHES[codePoint] === codePoint;
	}
	

	/**
	 * Class for spell checking inside a paragraph
	 * @param oSpellChecker
	 * @param isForceFullCheck
	 * @constructor
	 */
	function CParagraphSpellCheckerCollector(oSpellChecker, isForceFullCheck)
	{
		this.ContentPos   = new AscWord.CParagraphContentPos();
		this.SpellChecker = oSpellChecker;

		this.ParaBidi = oSpellChecker.Paragraph.isRtlDirection();
		this.Lang     = null;
		this.CurLcid  = -1;
		this.bWord    = false;
		this.sWord    = "";
		
		this.startRun      = null;
		this.startInRunPos = 0;
		this.endRun        = null;
		this.endInRunPos   = 0;
		
		this.Prefix   = null;
		
		this.apostrophe     = null;
		this.lastApostrophe = null;

		// Protection against spell checking in a large paragraph
		// TODO: Maybe the check should be changed from the number of elements passed to the execution time
		this.CheckedCounter = 0;
		this.CheckedLimit   = CHECKED_LIMIT;
		this.FindStart      = false;
		this.ForceFullCheck = !!isForceFullCheck;
	}
	/**
	 * Update the current position at the given depth
	 * @param nPos {number}
	 * @param nDepth {number}
	 */
	CParagraphSpellCheckerCollector.prototype.UpdatePos = function(nPos, nDepth)
	{
		this.ContentPos.Update(nPos, nDepth);
	};
	/**
	 * Get the current position at the given level
	 * @param nDepth
	 * @return {number}
	 */
	CParagraphSpellCheckerCollector.prototype.GetPos = function(nDepth)
	{
		return this.ContentPos.Get(nDepth);
	};
	/**
	 * Check whether the limit of possible checks in a paragraph per one timer pass has been exceeded
	 * @return {boolean}
	 */
	CParagraphSpellCheckerCollector.prototype.IsExceedLimit = function()
	{
		return (!this.ForceFullCheck && this.CheckedCounter >= this.CheckedLimit);
	};
	/**
	 * Increase the counter of checked elements
	 */
	CParagraphSpellCheckerCollector.prototype.IncreaseCheckedCounter = function()
	{
		this.CheckedCounter++;
	};
	/**
	 * Restart the counter
	 */
	CParagraphSpellCheckerCollector.prototype.ResetCheckedCounter = function()
	{
		this.CheckedCounter = 0;
	};
	/**
	 * If the check was paused and we are now looking for the start position
	 * @return {boolean}
	 */
	CParagraphSpellCheckerCollector.prototype.IsFindStart = function()
	{
		return this.FindStart;
	};
	/**
	 * Set whether we are looking for the place where we finished checking last time
	 * @param isFind {boolean}
	 */
	CParagraphSpellCheckerCollector.prototype.SetFindStart = function(isFind)
	{
		this.FindStart = isFind;
	};
	/**
	 * Get the possible prefix before a word (usually this is the "-" sign)
	 * @returns {number}
	 */
	CParagraphSpellCheckerCollector.prototype.GetPrefix = function()
	{
		if (this.Prefix && this.Prefix.IsHyphen())
			return this.Prefix.GetCharCode();

		return 0;
	};
	CParagraphSpellCheckerCollector.prototype.CheckPrefix = function(oItem)
	{
		this.Prefix = oItem;
	};
	/**
	 * This command stops assembling the element for spell checking
	 */
	CParagraphSpellCheckerCollector.prototype.FlushWord = function()
	{
		if (this.bWord)
		{
			this.SpellChecker.Add(this.startRun, this.startInRunPos, this.endRun, this.endInRunPos, this.sWord, this.CurLcid, this.GetPrefix(), 0, this.apostrophe);

			this.bWord = false;
			this.sWord = "";
			
			this.apostrophe     = null;
			this.lastApostrophe = null;
			this.CurLcid        = -1;
		}
	};
	/**
	 * @param {AscWord.CRunElementBase} oElement
	 * @param {CTextPr} oTextPr
	 * @param {AscWord.Run} run
	 * @param {number} inRunPos
	 */
	CParagraphSpellCheckerCollector.prototype.HandleRunElement = function(oElement, oTextPr, run, inRunPos)
	{
		if (this.IsWordLetter(oElement))
		{
			this.CheckLang(oElement.GetDirectionFlag());
			
			if (!this.bWord)
			{
				this.startRun      = run;
				this.startInRunPos = inRunPos;
				this.endRun        = run;
				this.endInRunPos   = inRunPos + 1;
				
				this.bWord = true;
				this.sWord = oElement.GetCharForSpellCheck(oTextPr.Caps);
			}
			else
			{
				if (this.lastApostrophe)
				{
					this.sWord += isCorrectApostrophe(this.lastApostrophe) ? String.fromCharCode(0x0027) : String.fromCharCode(0x0020);
					this.apostrophe     = APOSTROPHES[this.lastApostrophe];
					this.lastApostrophe = null;
				}
				
				this.sWord += oElement.GetCharForSpellCheck(oTextPr.Caps);
				
				this.endRun      = run;
				this.endInRunPos = inRunPos + 1;
			}
		}
		else if (this.bWord && this.IsApostrophe(oElement))
		{
			if (this.lastApostrophe)
				this.FlushWord();
			else
				this.lastApostrophe = oElement.GetCodePoint();
		}
		else
		{
			if (this.bWord)
			{
				this.SpellChecker.Add(this.startRun, this.startInRunPos, this.endRun, this.endInRunPos, this.sWord, this.CurLcid, this.GetPrefix(), oElement.IsDot() ? oElement.GetCharCode() : 0, this.apostrophe);
				this.bWord = false;
				this.sWord = "";
				this.apostrophe     = null;
				this.lastApostrophe = null;
				this.CheckPrefix(null);
			}
			else
			{
				this.CheckPrefix(oElement);
			}
		}

		this.IncreaseCheckedCounter();
	};
	CParagraphSpellCheckerCollector.prototype.HandleLang = function(lang)
	{
		this.Lang = lang;
	};
	CParagraphSpellCheckerCollector.prototype.IsPunctuation = function(oElement)
	{
		if (!oElement.IsPunctuation())
			return false;
		
		// Exceptions obtained empirically
		let nUnicode = oElement.GetCodePoint();
		return (!(0x2019 === nUnicode && lcid_frFR === this.CurLcid)
			&& !(0x2018 === nUnicode && (lcid_uzLatnUZ === this.CurLcid || lcid_uzCyrlUZ === this.CurLcid)));
	};
	CParagraphSpellCheckerCollector.prototype.IsWordLetter = function(oElement)
	{
		return (oElement.IsText() && !this.IsPunctuation(oElement) && !isNonLetter(oElement.GetCodePoint()));
	};
	CParagraphSpellCheckerCollector.prototype.IsApostrophe = function(oElement)
	{
		if (!oElement.IsText())
			return false;
		
		return !!(APOSTROPHES[oElement.GetCodePoint()]);
	};
	CParagraphSpellCheckerCollector.prototype.CheckLang = function(dirFlag)
	{
		let lcid = -1;
		if (AscBidi.DIRECTION_FLAG.LTR === dirFlag)
			lcid = this.Lang.Val;
		else if (AscBidi.DIRECTION_FLAG.RTL === dirFlag)
			lcid = this.Lang.Bidi;
		
		if (-1 === lcid)
			return;
		
		if (-1 !== this.CurLcid && this.CurLcid !== lcid)
			this.FlushWord();
		
		this.CurLcid = lcid;
	};

	/**
	 * Mark of the start of the element for checking
	 * @constructor
	 */
	function SpellMarkStart(spellCheckElement)
	{
		this.Element = spellCheckElement;
	}
	SpellMarkStart.prototype.getElement = function()
	{
		return this.Element;
	};
	SpellMarkStart.prototype.isStart = function()
	{
		return true;
	};
	SpellMarkStart.prototype.onAdd = function(pos, count)
	{
		if (this.Element.startInRunPos >= pos)
			this.Element.startInRunPos += count;
	};
	SpellMarkStart.prototype.onRemove = function(pos, count)
	{
		if (this.Element.startInRunPos > pos + count)
			this.Element.startInRunPos -= count;
		else if (this.Element.startInRunPos > pos)
			this.Element.startInRunPos = Math.max(0, pos);
	};
	SpellMarkStart.prototype.movePos = function(shift)
	{
		this.Element.startInRunPos += shift;
	};
	SpellMarkStart.prototype.getPos = function()
	{
		return this.Element.startInRunPos;
	};
	SpellMarkStart.prototype.isMisspelled = function()
	{
		return false === this.Element.Checked;
	};
	/**
	 * Mark of the end of the element for checking
	 * @constructor
	 */
	function SpellMarkEnd(spellCheckElement)
	{
		this.Element = spellCheckElement;
	}
	SpellMarkEnd.prototype.getElement = function()
	{
		return this.Element;
	};
	SpellMarkEnd.prototype.isStart = function()
	{
		return false;
	};
	SpellMarkEnd.prototype.onAdd = function(pos, count)
	{
		if (this.Element.endInRunPos >= pos)
			this.Element.endInRunPos += count;
	};
	SpellMarkEnd.prototype.onRemove = function(pos, count)
	{
		if (this.Element.endInRunPos > pos + count)
			this.Element.endInRunPos -= count;
		else if (this.Element.endInRunPos > pos)
			this.Element.endInRunPos = Math.max(0, pos);
	};
	SpellMarkEnd.prototype.movePos = function(shift)
	{
		this.Element.endInRunPos += shift;
	};
	SpellMarkEnd.prototype.getPos = function()
	{
		return this.Element.endInRunPos;
	};
	SpellMarkEnd.prototype.isMisspelled = function()
	{
		return false === this.Element.Checked;
	};
	
	//--------------------------------------------------------export----------------------------------------------------
	AscWord.CParagraphSpellCheckerCollector = CParagraphSpellCheckerCollector;
	
	window['AscWord'] = window['AscWord'] || {};
	window['AscWord'].SpellMarkStart = SpellMarkStart;
	window['AscWord'].SpellMarkEnd   = SpellMarkEnd;

})(window);
