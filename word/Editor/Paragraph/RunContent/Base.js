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
	// TODO: Get rid of using the TEXTWIDTH_DIVIDER constant outside this module
	const TEXTWIDTH_DIVIDER = 16384;

	/**
	 * Base class for elements lying inside a run
	 * @constructor
	 */
	function CRunElementBase()
	{
		this.Width = 0x00000000 | 0;
	}

	CRunElementBase.prototype.Type = para_RunBase;
	CRunElementBase.prototype.Get_Type = function()
	{
		return this.Type;
	};
	CRunElementBase.prototype.GetType = function()
	{
		return this.Type;
	};
	CRunElementBase.prototype.Draw = function(nX, nY, oGraphics, PDSE)
	{
	};
	CRunElementBase.prototype.Measure = function(oGraphics, oTextPr)
	{
		this.Width = 0x00000000 | 0;
	};
	CRunElementBase.prototype.GetWidth = function()
	{
		return (this.Width > 0 ? this.Width / TEXTWIDTH_DIVIDER : 0);
	};
	CRunElementBase.prototype.Set_Width = function(nWidth)
	{
		this.Width = (nWidth * TEXTWIDTH_DIVIDER) | 0;
	};
	CRunElementBase.prototype.SetWidth = function(nWidth)
	{
		this.Width = (nWidth * TEXTWIDTH_DIVIDER) | 0;
	};
	/**
	 * The GetWidth function returns the width of the object, this function returns the width of the object that it occupies
	 * inside a line. In fact, the difference is only for floating autoshapes
	 * @returns {number}
	 */
	CRunElementBase.prototype.GetInlineWidth = function()
	{
		return this.GetWidth();
	};
	CRunElementBase.prototype.GetWidthVisible = function()
	{
		if (undefined !== this.WidthVisible)
			return (this.WidthVisible > 0 ? this.WidthVisible / TEXTWIDTH_DIVIDER : 0);

		return (this.Width > 0 ? this.Width / TEXTWIDTH_DIVIDER : 0);
	};
	CRunElementBase.prototype.SetWidthVisible = function(nWidthVisible)
	{
		this.WidthVisible = (nWidthVisible * TEXTWIDTH_DIVIDER) | 0;
	};
	CRunElementBase.prototype.CanAddNumbering = function()
	{
		return true;
	};
	CRunElementBase.prototype.SetParent = function(oParent)
	{
	};
	CRunElementBase.prototype.GetRun = function()
	{
		return null;
	};
	CRunElementBase.prototype.GetInRunPos = function()
	{
		let run = this.GetRun();
		if (!run)
			return -1;
		
		return run.GetElementPosition(this);
	};
	CRunElementBase.prototype.GetInParagraphPos = function()
	{
		let run = this.GetRun();
		if (!run)
			return null;
		
		let paragraph = run.GetParagraph();
		if (!paragraph)
			return null;
		
		let inRunPos = this.GetInRunPos();
		if (-1 === inRunPos)
			return null;
		
		let paraPos = paragraph.GetPosByElement(run);
		if (!paraPos)
			return null;
		
		paraPos.Add(inRunPos);
		return paraPos;
	};
	CRunElementBase.prototype.SetParagraph = function(oParagraph)
	{
	};
	CRunElementBase.prototype.GetParagraph = function()
	{
		let run = this.GetRun();
		return run ? run.GetParagraph() : null;
	};
	CRunElementBase.prototype.IsInPermRange = function()
	{
		let paragraph = this.GetParagraph();
		if (!paragraph)
			return false;
		
		let paraPos = this.GetInParagraphPos();
		if (!paraPos)
			return null;
		
		return paragraph.GetPermRangesByPos(paraPos).length > 0;
	};
	CRunElementBase.prototype.Copy = function()
	{
		return new this.constructor();
	};
	CRunElementBase.prototype.Write_ToBinary = function(Writer)
	{
		// Long : Type
		Writer.WriteLong(this.Type);
	};
	CRunElementBase.prototype.Read_FromBinary = function(Reader)
	{
	};
	CRunElementBase.prototype.RemoveThisFromDocument = function()
	{
		let run = this.GetRun();
		if (!run)
			return false;
		
		let inRunPos = run.GetElementPosition(this);
		if (-1 === inRunPos)
			return false;
		
		run.RemoveFromContent(inRunPos, 1, true);
		return true;
	};
	CRunElementBase.prototype.SelectThisElement = function()
	{
		let run = this.GetRun();
		if (!run || !run.IsUseInDocument())
			return false;
		
		let paragraph = run.GetParagraph();
		if (!paragraph)
			return false;
		
		let docContent = paragraph.GetTopDocumentContent();
		if (!docContent)
			return false;
		
		docContent.RemoveSelection();
		
		let inRunPos = this.GetInRunPos();
		
		run.Make_ThisElementCurrent(false);
		run.SetCursorPosition(inRunPos);
		let startPos = docContent.GetContentPosition(false);
		
		run.SetCursorPosition(inRunPos + 1);
		let endPos = docContent.GetContentPosition(false);
		
		docContent.RemoveSelection();
		docContent.SetSelectionByContentPositions(startPos, endPos);
		return true;
	};
	CRunElementBase.prototype.MoveCursorToElement = function(isBefore)
	{
		let run = this.GetRun();
		if (!run || !run.IsUseInDocument())
			return false;
		
		let paragraph = run.GetParagraph();
		if (!paragraph)
			return false;
		
		let docContent = paragraph.GetTopDocumentContent();
		if (!docContent)
			return false;
		
		docContent.RemoveSelection();
		
		let inRunPos = this.GetInRunPos();
		
		run.Make_ThisElementCurrent(false);
		run.SetCursorPosition(isBefore ? inRunPos : inRunPos + 1);
		return true;
	};
	/**
	 * Whether a line can start with this element
	 * @returns {boolean}
	 */
	CRunElementBase.prototype.CanBeAtBeginOfLine = function()
	{
		return true;
	};
	/**
	 * Whether a line can end with this element
	 * @returns {boolean}
	 */
	CRunElementBase.prototype.CanBeAtEndOfLine = function()
	{
		return true;
	};
	/**
	 * Which autocorrects we can perform on the input of this element
	 * @returns {number}
	 */
	CRunElementBase.prototype.GetAutoCorrectFlags = function()
	{
		return AscWord.AUTOCORRECT_FLAGS_NONE;
	};
	/**
	 * Whether this element is a punctuation character
	 * @returns {boolean}
	 */
	CRunElementBase.prototype.IsPunctuation = function()
	{
		return false;
	};
	/**
	 * Check whether the element is a period character
	 * @returns {boolean}
	 */
	CRunElementBase.prototype.IsDot = function()
	{
		return false;
	};
	/**
	 * Check whether the element is an exclamation mark character
	 * @returns {boolean}
	 */
	CRunElementBase.prototype.IsExclamationMark = function()
	{
		return false;
	};
	/**
	 * Check whether the element is a question mark character
	 * @returns {boolean}
	 */
	CRunElementBase.prototype.IsQuestionMark = function()
	{
		return false;
	};
	/**
	 * Check whether the element is a sentence end character
	 * @returns {boolean}
	 */
	CRunElementBase.prototype.IsSentenceEndMark = function()
	{
		return (this.IsDot() ||this.IsQuestionMark() || this.IsExclamationMark());
	};
	/**
	 * Whether this element is a hyphen character
	 * @returns {boolean}
	 */
	CRunElementBase.prototype.IsHyphen = function()
	{
		return false;
	};
	/**
	 * @param {CRunElementBase} oElement
	 * @returns {boolean}
	 */
	CRunElementBase.prototype.IsEqual = function(oElement)
	{
		return (this.Type === oElement.Type)
	};
	/**
	 * Whether a word break needs to be placed after this element
	 * @returns {boolean}
	 */
	CRunElementBase.prototype.IsSpaceAfter = function()
	{
		return false;
	};
	/**
	 * Whether a word break can be placed before this element
	 * @returns {boolean}
	 */
	CRunElementBase.prototype.IsSpaceBefore = function()
	{
		return false;
	};
	/**
	 * Whether a hyphen needs to be placed for automatic hyphenation
	 * @returns {boolean}
	 */
	CRunElementBase.prototype.isHyphenAfter = function()
	{
		return false;
	};
	/**
	 * Whether this element is a letter (not a digit, not a punctuation mark, etc.)
	 * @returns {boolean}
	 */
	CRunElementBase.prototype.IsLetter = function()
	{
		return false;
	};
	/**
	 * Whether the data of this element needs to be saved when saving the recalculation state
	 * @returns {boolean}
	 */
	CRunElementBase.prototype.IsNeedSaveRecalculateObject = function()
	{
		return false;
	};
	/**
	 * Whether this element is a digit
	 * @returns {boolean}
	 */
	CRunElementBase.prototype.IsDigit = function()
	{
		return false;
	};
	/**
	 * Whether this element is a whitespace character
	 * @returns {boolean}
	 */
	CRunElementBase.prototype.IsSpace = function()
	{
		return false;
	};
	/**
	 * Convert to an element for search
	 * @returns {?CSearchTextItemBase}
	 */
	CRunElementBase.prototype.ToSearchElement = function(oProps)
	{
		return null;
	};
	/**
	 * Convert to an element of a math run
	 * @returns {?CMathBaseText}
	 */
	CRunElementBase.prototype.ToMathElement = function()
	{
		return null;
	};
	/**
	 * Whether this element is an autoshape
	 * @returns {boolean}
	 */
	CRunElementBase.prototype.IsDrawing = function()
	{
		return false;
	};
	/**
	 * Whether this element is a text element (but not a space and not a tab)
	 * @returns {boolean}
	 */
	CRunElementBase.prototype.IsText = function()
	{
		return false;
	};
	/**
	 * Whether this element is a special text element for pdf
	 * @returns {boolean}
	 */
	CRunElementBase.prototype.IsPdfText = function()
	{
		return false;
	};
	/**
	 * Whether this element is a text element inside a mathematical expression
	 * @returns {boolean}
	 */
	CRunElementBase.prototype.IsMathText = function()
	{
		return false;
	};
	/**
	 * @returns {boolean}
	 */
	CRunElementBase.prototype.IsTab = function()
	{
		return false;
	};
	/**
	 * @returns {boolean}
	 */
	CRunElementBase.prototype.IsParaEnd = function()
	{
		return false;
	};
	/**
	 * @returns {boolean}
	 */
	CRunElementBase.prototype.IsReference = function()
	{
		return false;
	};
	/**
	 * @returns {boolean}
	 */
	CRunElementBase.prototype.IsFieldChar = function()
	{
		return false;
	};
	/**
	 * @returns {boolean}
	 */
	CRunElementBase.prototype.IsInstrText = function()
	{
		return false;
	};
	/**
	 * @returns {AscWord.fontslot_Unknown}
	 */
	CRunElementBase.prototype.GetFontSlot = function(oTextPr)
	{
		return AscWord.fontslot_Unknown;
	};
	/**
	 * Whether the element is text from ComplexScript
	 * @returns {boolean}
	 */
	CRunElementBase.prototype.IsCS = function()
	{
		return this.GetFontSlot() === AscWord.fontslot_CS;
	};
	/**
	 * @returns {boolean}
	 */
	CRunElementBase.prototype.IsBreak = function()
	{
		return false;
	};
	/**
	 * @returns {boolean}
	 */
	CRunElementBase.prototype.IsLigature = function()
	{
		return false;
	};
	/**
	 * @returns {boolean}
	 */
	CRunElementBase.prototype.IsCombiningMark = function()
	{
		return false;
	};
	/**
	 * return {AscBidi.TYPE}
	 */
	CRunElementBase.prototype.getBidiType = function()
	{
		return AscBidi.TYPE.ON;
	};
	/**
	 * @returns {AscBidi.DIRECTION_FLAG}
	 */
	CRunElementBase.prototype.GetDirectionFlag = function()
	{
		return AscBidi.DIRECTION_FLAG.Other;
	};
	/**
	 * @return {number}
	 */
	CRunElementBase.prototype.GetCombWidth = function()
	{
		return this.GetWidth();
	};
	CRunElementBase.prototype.SetGaps = function(nLeftGap, nRightGap, nCellWidth)
	{
	};
	CRunElementBase.prototype.ResetGapBackground = function()
	{
		this.RGapCount     = undefined;
		this.RGapCharCode  = undefined;
		this.RGapCharWidth = undefined;
		this.RGapShift     = undefined;
		this.RGapFontSlot  = undefined;
		this.RGapFont      = undefined;
	};
	CRunElementBase.prototype.SetGapBackground = function(nCount, nCharCode, nCombWidth, oContext, sFont, oTextPr, oTheme, nCombBorderW)
	{
		this.RGapCount    = nCount;
		this.RGapCharCode = nCharCode;
		this.RGapFontSlot = AscWord.GetFontSlotByTextPr(nCharCode, oTextPr);

		if (sFont)
		{
			this.RGapFont = sFont;

			var oCurTextPr = oTextPr.Copy();
			oCurTextPr.SetFontFamily(sFont);

			oContext.SetTextPr(oCurTextPr, oTheme);
			oContext.SetFontSlot(this.RGapFontSlot, oTextPr.getFontCoef());
		}

		this.RGapCharWidth = !nCharCode ? nCombBorderW : Math.max(oContext.MeasureCode(nCharCode).Width + oTextPr.Spacing + nCombBorderW, nCombBorderW);
		this.RGapShift     = Math.max(nCombWidth, this.RGapCharWidth);

		if (sFont)
			oContext.SetTextPr(oTextPr, oTheme);
	};
	CRunElementBase.prototype.DrawGapsBackground = function(X, Y, oGraphics, PDSE, oTextPr)
	{
		if (!this.RGapCharCode)
			return;

		if (this.RGapFont)
		{
			let oCurTextPr = oTextPr.Copy();
			oCurTextPr.SetFontFamily(this.RGapFont);

			oGraphics.SetTextPr(oCurTextPr, PDSE.Theme);
			oGraphics.SetFontSlot(this.RGapFontSlot, oTextPr.getFontCoef());
		}

		if (this.RGap && this.RGapCount)
		{
			X += this.GetWidth();

			let nShift = (this.RGapShift - this.RGapCharWidth) / 2;
			for (let nIndex = 0; nIndex < this.RGapCount; ++nIndex)
			{
				X -= nShift + this.RGapCharWidth;
				oGraphics.FillTextCode(X, Y, this.RGapCharCode);
				X -= nShift;
			}
		}

		if (this.RGapFont)
			oGraphics.SetTextPr(oTextPr, PDSE.Theme);
	};
	//--------------------------------------------------------export----------------------------------------------------
	window['AscWord'] = window['AscWord'] || {};
	window['AscWord'].CRunElementBase   = CRunElementBase;
	window['AscWord'].TEXTWIDTH_DIVIDER = TEXTWIDTH_DIVIDER;

})(window);

