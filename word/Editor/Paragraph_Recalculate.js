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

// Import
var g_oTextMeasurer = AscCommon.g_oTextMeasurer;
var c_oAscSectionBreakType    = Asc.c_oAscSectionBreakType;

// TODO: Fast recalculations are disabled in headers/footers. Need to implement.

/**
 * Here we try to quickly recalculate the current paragraph. If the fast recalculation works, then the pages
 * that need to be redrawn are returned, otherwise an empty array is returned.
 * @returns {*}
 */
Paragraph.prototype.Recalculate_FastWholeParagraph = function()
{
    if (this.Pages.length <= 0 || undefined === this.Parent)
        return [];

    if (true === this.Parent.IsHdrFtr(false))
        return [];

    // We do not start the fast recalculation when the paragraph is in an autoshape with the flag of fitting the size to the content size set,
    // since when calculating the content a recalculation at the new sizes will be required.
    if(true === this.Parent.Check_AutoFit())
    {
        return [];
    }

    // TODO: We disable this speed-up in tables, since tables already have their own speed-up. But this speed-up can also
    // be enabled, for this we need to check whether the MinMax widths have changed and whether we are typing in the header row.
	var oCell = this.IsTableCellContent(true);
    if (oCell && oCell.GetTable())
	{
		if (tbllayout_AutoFit === oCell.GetTable().Get_CompiledPr(false).TablePr.TableLayout || oCell.IsInHeader(true))
			return [];
	}

    // If the changes happen in a special empty paragraph at the end of a section, then we run the ordinary recalculation
    if (this.bFromDocument && this.LogicDocument && (!this.LogicDocument.Pages[this.GetAbsoluteStartPage()] || true === this.LogicDocument.Pages[this.GetAbsoluteStartPage()].Check_EndSectionPara(this)))
        return [];

    // If the paragraph is a frame with automatic width, we need to recalculate in the ordinary way
    if (1 === this.Lines.length && true !== this.Is_Inline())
        return [];

	this.SetIsRecalculated(true);

    // Here we separately handle the cases of fast recalculation of paragraphs that were split into 1-2
    // pages. If the paragraph was split into more than 2 pages, then such a speed-up no longer makes sense.
	// In both situations we need to check that EndInfo remained the same, otherwise a recalculation is required
    if (1 === this.Pages.length)
    {
        // If the paragraph was initially split into 1 page, then we check that after the recalculation it
        // is also split into 1 page, in addition we check whether the paragraph borders have changed, and check
        // the last line for pageBreak/columnBreak, and during the recalculation we look whether the position of the
        // flow objects anchored to this paragraph changes, in addition, if for some reason the recalculation returns
        // not recalcresult_NextElement, then we also cancel the fast recalculation
		
		

		var oEndInfo             = this.GetEndInfo().Copy();
        var OldBounds            = this.Pages[0].Bounds;
        var isPageBreakLastLine1 = this.Lines[this.Lines.length - 1].Info & paralineinfo_BreakPage;
        var isPageBreakLastLine2 = this.Lines[this.Lines.length - 1].Info & paralineinfo_BreakRealPage;
        var FastRecalcResult     = this.Recalculate_Page(0, true, true);

		if (!this.GetEndInfo().IsEqual(oEndInfo))
			return [];

        if (FastRecalcResult & recalcresult_NextElement
            && 1 === this.Pages.length
            && true === this.Pages[0].Bounds.Compare(OldBounds)
            && this.Lines.length > 0
            && isPageBreakLastLine1 === (this.Lines[this.Lines.length - 1].Info & paralineinfo_BreakPage)
            && isPageBreakLastLine2 === (this.Lines[this.Lines.length - 1].Info & paralineinfo_BreakRealPage))
        {
            //console.log("Recalc Fast WholeParagraph 1 page");
            return [this.GetAbsolutePage(0)];
        }
    }
    else if (2 === this.Pages.length)
    {
		var oEndInfo = this.GetEndInfo().Copy();

        // If the paragraph was initially split into 2 pages, then we check that after the recalculation it
        // is also split into 2 pages, in addition we check whether the paragraph borders have changed on each page,
        // and during the recalculation we look whether the position of the flow objects anchored to this paragraph changes.
        // In addition, if for some reason the recalculation returns not recalcresult_NextPage on the first page, or not
        // recalcresult_NextElement, then we also cancel the fast recalculation.
        var OldBounds_0 = this.Pages[0].Bounds;
        var OldBounds_1 = this.Pages[1].Bounds;

        var isPageBreakLastLine1 = this.Lines[this.Lines.length - 1].Info & paralineinfo_BreakPage;
        var isPageBreakLastLine2 = this.Lines[this.Lines.length - 1].Info & paralineinfo_BreakRealPage;

        // To protect against incorrect behavior related to moving a paragraph to a new page,
        // we will track whether the paragraph initially started on a new page, and whether it starts on
        // a new page now.
        var OldStartFromNewPage = this.Pages[0].StartLine < 0 ? true : false;

        // To protect against incorrect behavior with widow lines, we will track the number of lines
        // if it is less than or equal to 2 on any page before/after the recalculation.
        var OldLinesCount_0 = this.Pages[0].EndLine - this.Pages[0].StartLine + 1;
        var OldLinesCount_1 = this.Pages[1].EndLine - this.Pages[1].StartLine + 1;

		var FastRecalcResult = this.Recalculate_Page(0, true, true);

		if (!(FastRecalcResult & recalcresult_NextPage))
			return [];

        FastRecalcResult = this.Recalculate_Page(1, true, true);
        if (!(FastRecalcResult & recalcresult_NextElement))
            return [];

        // Compare the number of pages (although it should be 2 by this moment) and the borders of each page
        if (2 !== this.Pages.length || true !== this.Pages[0].Bounds.Compare(OldBounds_0) || true !== this.Pages[1].Bounds.Compare(OldBounds_1))
            return [];

        // Compare the presence of pageBreak/columnBreak in the last line
        if (this.Lines.length <= 0
            || isPageBreakLastLine1 !== (this.Lines[this.Lines.length - 1].Info & paralineinfo_BreakPage)
            || isPageBreakLastLine2 !== (this.Lines[this.Lines.length - 1].Info & paralineinfo_BreakRealPage))
            return [];

        // Check for an empty first page
        var StartFromNewPage = this.Pages[0].StartLine < 0 ? true : false;
        if (StartFromNewPage !== OldStartFromNewPage)
            return [];

        // If the paragraph started on a new page, then there is no need to check it for widow lines
        if (true !== StartFromNewPage)
        {
            var LinesCount_0 = this.Pages[0].EndLine - this.Pages[0].StartLine + 1;
            var LinesCount_1 = this.Pages[1].EndLine - this.Pages[1].StartLine + 1;

            if ((OldLinesCount_0 <= 2 || LinesCount_0 <= 2) && OldLinesCount_0 !== LinesCount_0)
                return [];

            if ((OldLinesCount_1 <= 2 || LinesCount_1 <= 2) && OldLinesCount_1 !== LinesCount_1)
                return [];
        }

		if (!this.GetEndInfo().IsEqual(oEndInfo))
			return [];

        //console.log("Recalc Fast WholeParagraph 2 pages");

        // If the paragraph starts on a new page, then there is no need to redraw the first page, since it
        // was initially empty, and is empty now.

        if (true === StartFromNewPage)
        {
            return [this.GetAbsolutePage(1)];
        }
        else
        {
            var PageAbs0 = this.GetAbsolutePage(0);
            var PageAbs1 = this.GetAbsolutePage(1);
            if (PageAbs0 !== PageAbs1)
                return [PageAbs0, PageAbs1];
            else
                return [PageAbs0];
        }
    }

    return [];
};
/**
 * Event, if the paragraph was quickly recalculated
 */
Paragraph.prototype.OnFastRecalculate = function()
{
	let topDocument = this.GetTopDocumentContent();
	if (topDocument && (topDocument instanceof AscWord.FootEndnote))
		topDocument.OnFastRecalculate();
};
/**
 * We try to quickly calculate the segment in which the changes occurred, and if nothing shifted, then
 * we redraw the page, otherwise we run the ordinary recalculation.
 * @param {CParaPos} oParaPos
 * @returns {*} -1 if the fast recalculation did not work out, or the number of the page that needs to be redrawn
 */
Paragraph.prototype.RecalculateFastRunRange = function(oParaPos)
{
	if (this.Pages.length <= 0)
        return -1;

    if (true === this.Parent.IsHdrFtr(false))
        return -1;

    if (!oParaPos)
        return -1;

    var Line  = oParaPos.Line;
    var Range = oParaPos.Range;

    // This is possible if a long recalculation was going on (for example, because of changes by a second user) and at the same time
	// a fast one was started (typing a character). The long recalculation managed to reset the calculation of this paragraph, but did not recalculate the paragraph
	// to the end, and in the meantime a fast recalculation was requested for this paragraph.
    if (this.Lines.length <= oParaPos.Line)
    	return -1;

    // TODO: We disable this speed-up in tables, since tables already have their own speed-up. But this speed-up can also
    // be enabled, for this we need to check whether the MinMax widths have changed and whether we are typing in the header row.
    if ( undefined === this.Parent || true === this.IsTableCellContent() )
        return -1;

    // We do not start the fast recalculation when the paragraph is in an autoshape with the flag of fitting the size to the content size set,
    // since when calculating the content a recalculation at the new sizes will be required.
    if(true === this.Parent.Check_AutoFit())
    {
        return -1;
    }

    // If we are in a line that was completely moved because of wrapping, and we add a space, or
    // delete a character, then we must run the ordinary recalculation, since the first word may start fitting in the wrapping
    // gaps that we do not have in the line segments
    if ( true === this.Lines[Line].RangeY )
    {
        // TODO: Add a check for adding a space and deleting
        return -1;
    }

    // If we have a PageBreak in the line, we run the ordinary recalculation, or if this is an empty paragraph.
    if (this.Lines[Line].Info & paralineinfo_BreakPage || (this.Lines[Line].Info & paralineinfo_Empty &&  this.Lines[Line].Info & paralineinfo_End))
        return  -1;

    if ( 0 === Line && 0 === Range && undefined !== this.Get_SectionPr() )
    {
        return -1;
    }

    // If our paragraph is a frame with automatic width, then we recalculate in the ordinary way
    // TODO: Improve this check
    if ( 1 === this.Lines.length && true !== this.Is_Inline() )
        return -1;


	// We must recalculate at least 3 segments: the current, the previous and the next, because when deleting an element
    // or adding a space the first word in this segment may fit in the previous segment, and besides, when
    // deleting there may be a case when we determined the segment incorrectly (i.e. took an earlier one). But there may be
    // a case in which the previous and/or next segments are empty, i.e. there is not a single text element in them
    // then we start checking from the segment that has at least something in it.

	var PrevLine  = Line;
	var PrevRange = Range;

	while (PrevLine >= 0)
	{
		PrevRange--;

		if (PrevRange < 0)
		{
			PrevLine--;

			if (PrevLine < 0)
				break;

			PrevRange = this.Lines[PrevLine].Ranges.length - 1;
		}

		if (!this.IsEmptyRange(PrevLine, PrevRange))
			break;
	}

	if (PrevLine < 0)
	{
		PrevLine  = Line;
		PrevRange = Range;
	}

	var NextLine  = Line;
	var NextRange = Range;

	var LinesCount = this.Lines.length;

	while (NextLine <= LinesCount - 1)
	{
		NextRange++;

		if (NextRange > this.Lines[NextLine].Ranges.length - 1)
		{
			NextLine++;

			if (NextLine > LinesCount - 1)
				break;

			NextRange = 0;
		}

		if (!this.IsEmptyRange(NextLine, NextRange))
			break;
	}

	if (NextLine > LinesCount - 1)
	{
		NextLine  = Line;
		NextRange = Range;
	}

	// It is important that here we form the text without taking hyphenation into account (i.e. not Temporary), but at the same time we do not remove the Temporary flag
	// itself from the text elements, since it is calculated in the course of Recalculate_Range,
	// and for all lines not participating in the fast recalculation we must keep everything as is
	this.ShapeText();
	this.ShapeTextInRange(this.Get_StartRangePos2(Line, Range), this.Get_EndRangePos2(Line, Range));
	
	this.HyphenateText();

	// If the segment in which the changes occurred is a segment with numbering, then we need to run
	// the ordinary recalculation.
	if (null !== this.Numbering.Item && (PrevLine < this.Numbering.Line || (PrevLine === this.Numbering.Line && PrevRange <= this.Numbering.Range)))
	{
		// TODO: Add a check of the change itself, whether the numbering has moved
		var CompiledParaPr = this.Get_CompiledPr2(false).ParaPr;
		if (this.Numbering.Type === para_Numbering)
		{
			var NumPr = CompiledParaPr.NumPr;
			if (undefined !== NumPr && undefined !== NumPr.NumId && 0 !== NumPr.NumId && "0" !== NumPr.NumId)
			{
				return -1;
			}
		}
		else
		{
			var Bullet = this.Numbering.Bullet;
			if (Bullet && null !== Bullet.m_oTextPr && null !== Bullet.m_nNum && null != Bullet.m_sString && Bullet.m_sString.length !== 0)
			{
				return -1;
			}
		}
	}

	// If we got to this place, it means the fast recalculation of the segment is allowed
    var CurLine  = PrevLine;
    var CurRange = PrevRange;

    // TODO: To enable this check we need to run through the line and recalculate Line.Info
    // var arrLinesMetrics = [];
    // for (var nLineIndex = 0; nLineIndex <= NextLine - CurLine; ++nLineIndex)
	// {
	// 	arrLinesMetrics.push(this.Lines[CurLine + nLineIndex].Metrics.Copy());
	// }

	var Result;
    while ( ( CurLine < NextLine ) || ( CurLine === NextLine && CurRange <= NextRange ) )
    {
        var TempResult = this.recalculateRangeFast(CurRange, CurLine);
        if ( -1 === TempResult )
			return -1;

        if ( CurLine === Line && CurRange === Range )
            Result = TempResult;

        CurRange++;

        if ( CurRange > this.Lines[CurLine].Ranges.length - 1 )
        {
            CurLine++;
            CurRange = 0;
        }
    }

    // var oParaPr = this.Get_CompiledPr2(false).ParaPr;
	// var oPRS    = this.m_oPRSW;
	// for (var nLineIndex = PrevLine; nLineIndex <= NextLine; ++nLineIndex)
	// {
	// 	oPRS.Reset_Line();
	// 	this.Lines[nLineIndex].Metrics.Reset();
	// 	this.private_RecalculateLineMetrics(nLineIndex, oParaPos.Page, oPRS, oParaPr);
	//
	// 	if (!this.Lines[nLineIndex].Metrics.IsEqual(arrLinesMetrics[nLineIndex - PrevLine]))
	// 		return null;
	// }

    // During the recalculation we reset the binding of the cursor to the line.
    this.CurPos.Line  = -1;
    this.CurPos.Range = -1;

    this.RequestSpellCheck();
	this.SetIsRecalculated(true);

	//console.log("Recalc Fast Range");

    return this.GetAbsolutePage(Result);
};

/**
 * A function for recalculating a page of the paragraph.
 * @param {number} CurPage - The number of the page that needs to be recalculated (the relative page number for the paragraph).
 * The previous page MUST be recalculated if a non-zero value is given.
 * @param {boolean} isStart - An obsolete parameter, added for compatibility
 * @param {boolean} isFast - whether the recalculation is fast
 * @returns {*} The recalculation result is returned
 */
Paragraph.prototype.Recalculate_Page = function(CurPage, isStart, isFast)
{
	if (0 === CurPage)
	{
		this.CalculatedFrame = null;
		this.ShapeText();
		this.HyphenateText();
	}

    this.Clear_NearestPosArray();

    // During the recalculation we reset the binding of the cursor to the line.
    this.CurPos.Line  = -1;
    this.CurPos.Range = -1;
	this.SetIsRecalculated(true);

    this.FontMap.NeedRecalc = true;

    this.RequestSpellCheck();
    this.RecalculateEndInfo(isFast, true);

	var RecalcResult = this.private_RecalculatePage( CurPage, isFast );

    this.private_CheckColumnBreak(CurPage);

    this.Parent.RecalcInfo.Reset_WidowControl();
	
	if (RecalcResult & recalcresult_NextElement)
	{
		if (window['AscCommon'].g_specialPasteHelper && window['AscCommon'].g_specialPasteHelper.showButtonIdParagraph === this.GetId())
			window['AscCommon'].g_specialPasteHelper.SpecialPasteButtonById_Show();
		
		this.UpdateLineNumbersInfo();
		
		if (this.Get_SectionPr())
			RecalcResult = recalcresult_NextSection;
	}
	
	this.Sections[this.Sections.length - 1].endPage = CurPage;
	
	return RecalcResult;
};

/**
 * A function for recalculating a page of the paragraph so that there is nothing on this page. It is used when, because of
 * the recalculation of a floating autoshape, we need to go straight to the next page, skipping several columns.
 * @param {number} PageIndex - The number of the page whose recalculation we skip. (the previous page MUST be
 * recalculated if this is a non-zero value)
 */
Paragraph.prototype.Recalculate_SkipPage = function(PageIndex)
{
    if (0 === PageIndex)
    {
        this.StartFromNewPage();
    }
    else
    {
        var PrevPage = this.Pages[PageIndex - 1];

        var EndLine       = Math.max(PrevPage.StartLine, PrevPage.EndLine); // In case the previous page is also empty
        var NewPage       = new CParaPage(PrevPage.X, PrevPage.Y, PrevPage.XLimit, PrevPage.YLimit, EndLine);
        NewPage.StartLine = EndLine;
        NewPage.EndLine   = EndLine - 1;
        NewPage.TextPr    = PrevPage.TextPr;

        this.Pages[PageIndex] = NewPage;
    }
};

/**
 * A function for saving the recalculation object.
 * @returns {*} An object (CParagraphRecalculateObject) with information about the current recalculation of the paragraph is returned
 */
Paragraph.prototype.SaveRecalculateObject = function()
{
	var RecalcObj = new CParagraphRecalculateObject();
	RecalcObj.Save(this);
	return RecalcObj;
};

/**
 * Loading a previously saved recalculation.
 * @param RecalcObj (CParagraphRecalculateObject)
 */
Paragraph.prototype.LoadRecalculateObject = function(RecalcObj)
{
    RecalcObj.Load(this);
};

/**
 * Clearing the calculation classes of the paragraph.
 */
Paragraph.prototype.PrepareRecalculateObject = function()
{
	this.Pages = [];
	this.Lines = [];

	var Count = this.Content.length;
	for (var Index = 0; Index < Count; Index++)
	{
		this.Content[Index].PrepareRecalculateObject();
	}
};

/**
 * Recalculate the first page of the paragraph so that it starts on a new page.
 */
Paragraph.prototype.StartFromNewPage = function()
{
    this.Pages.length = 1;
    this.Pages[0] = new CParaPage(this.X, this.Y, this.XLimit, this.YLimit, 0);

    // Add a page break
    this.Pages[0].Set_EndLine(-1);
    this.Lines[-1] = new CParaLine();
};
/**
 * Fast recalculation of the given segment
 * @param {number} iRange - segment number
 * @param {number} iLine - line number
 * @returns {number} -1 - if a full recalculation is required, or the number of the current page
 */
Paragraph.prototype.recalculateRangeFast = function(iRange, iLine)
{
	let wrapState = AscWord.ParagraphStatePool.getWrapState();
	wrapState.SetFast(true);
	let result = this.private_RecalculateFastRange(wrapState, iRange, iLine);
	AscWord.ParagraphStatePool.release(wrapState);
	return result;
};
Paragraph.prototype.private_RecalculateFastRange       = function(PRS, CurRange, CurLine)
{
    // Determine the page number
    var CurPage  = 0;
    var PagesLen = this.Pages.length;
    for ( var TempPage = 0; TempPage < PagesLen; TempPage++ )
    {
        var __Page = this.Pages[TempPage];
        if ( CurLine <= __Page.EndLine && CurLine >= __Page.FirstLine )
        {
            CurPage = TempPage;
            break;
        }
    }

    if ( -1 === CurPage )
        return -1;

    var ParaPr = this.Get_CompiledPr2(false).ParaPr;
	
	let contentFrame = this.GetPageContentFrame(CurPage);
	
	let XStart = contentFrame.X;
	let YStart = contentFrame.Y;
	let XLimit = contentFrame.XLimit;
	let YLimit = contentFrame.YLimit;

    PRS.XStart = XStart;
    PRS.YStart = YStart;
    PRS.XLimit = XLimit;// - ParaPr.Ind.Right;
    PRS.YLimit = YLimit;

    // Reset the PRS parameters for the line and the segment
    PRS.Reset_Line();

    PRS.Page  = CurPage;
    PRS.Line  = CurLine;
    PRS.Range = CurRange;

    PRS.Ranges      = this.Lines[CurLine].Ranges;
    PRS.RangesCount = this.Lines[CurLine].Ranges.length - 1;

    PRS.Paragraph = this;

    var Line  = this.Lines[CurLine];
    var Range = Line.Ranges[CurRange];

    let nStartPos = Range.StartPos;
    let nEndPos   = Range.EndPos;

    // Update the recalculation state
	PRS.resetRange(Range);

	let arrSavedLines = [];
	for (let nPos = nStartPos; nPos <= nEndPos; ++nPos)
	{
		arrSavedLines.push(this.Content[nPos].SaveRecalculateObject(true));
	}

	for (let nPos = nStartPos; nPos <= nEndPos; ++nPos)
	{
		let oItem = this.Content[nPos];
		if (para_Math === oItem.Type)
		{
			// TODO: This check should be moved to the paragraph content change
			oItem.Set_Inline(true !== this.CheckMathPara(nPos));
			PRS.bFastRecalculate = true; // so as not to accidentally update StartLine (Recalculate_Reset)
		}

		PRS.Update_CurPos(nPos, 0);

		oItem.Recalculate_Range(PRS, ParaPr, 1);

		if (PRS.NewRange && PRS.MoveToLBP && PRS.LongWord)
		{
			if (PRS.LineBreakPos.Get(0) !== nEndPos)
				return -1;

			break;
		}
		else if ((true === PRS.NewRange && nPos !== nEndPos) || (nPos === nEndPos && true !== PRS.NewRange))
		{
			return -1;
		}
		else if (nPos === nEndPos && true === PRS.NewRange && true === PRS.MoveToLBP)
		{
			var BreakPos = PRS.LineBreakPos.Get(0);
			if (BreakPos !== nPos)
				return -1;
			else
				oItem.Recalculate_Set_RangeEndPos(PRS, PRS.LineBreakPos, 1);
		}
	}

	for (let nPos = nStartPos; nPos <= nEndPos; ++nPos)
	{
		let oLines = arrSavedLines[nPos - nStartPos];
		let oItem  = this.Content[nPos];

		if (!oLines.Compare(CurLine, CurRange, oItem))
			return -1;

		oItem.LoadRecalculateObject(arrSavedLines[nPos - nStartPos], this);
	}

    // TODO: Here the recalculations are done for the whole line, not for a specific segment.
    if (!(this.private_RecalculateLineAlign(CurLine, CurPage, PRS, ParaPr, true) & recalcresult_NextElement))
        return -1;

    return CurPage;
};
Paragraph.prototype.private_RecalculatePage = function(CurPage, isFast)
{
	let wrapState = AscWord.ParagraphStatePool.getWrapState();
	wrapState.SetFast(isFast);
	let result = this.private_RecalculatePageInternal(wrapState, CurPage, true);
	AscWord.ParagraphStatePool.release(wrapState);
	return result;
};
Paragraph.prototype.private_RecalculatePageInternal = function(PRS, CurPage, bFirstRecalculate)
{
	PRS.Reset_Page(this, CurPage);

    var Pr     = this.Get_CompiledPr();
    var ParaPr = Pr.ParaPr;

	// hidden paragraph in the editable final view: no spacing and no page break before it
	if (this.IsHiddenInReview())
	{
		ParaPr = ParaPr.Copy();
		ParaPr.Spacing.Before            = 0;
		ParaPr.Spacing.After             = 0;
		ParaPr.Spacing.BeforeAutoSpacing = false;
		ParaPr.Spacing.AfterAutoSpacing  = false;
		ParaPr.PageBreakBefore           = false;
	}

    var CurLine = (CurPage > 0 ? this.Pages[CurPage - 1].EndLine + 1 : 0);
    //-------------------------------------------------------------------------------------------------------------
    // Handle the "keep with next" setting
    //-------------------------------------------------------------------------------------------------------------
    if (false === this.private_RecalculatePageKeepNext(CurPage, PRS, ParaPr))
        return PRS.RecalcResult;

    //-------------------------------------------------------------------------------------------------------------
    // Get the initial coordinates of the paragraph
    //-------------------------------------------------------------------------------------------------------------
    this.private_RecalculatePageXY(CurLine, CurPage, PRS, ParaPr);

    //-------------------------------------------------------------------------------------------------------------
    // Do the checks of whether the paragraph needs to be moved to a new page right away
    //-------------------------------------------------------------------------------------------------------------
    if (false === this.private_RecalculatePageBreak(CurLine, CurPage, PRS,ParaPr))
	{
		this.Recalculate_PageEndInfo(null, CurPage);
		return PRS.RecalcResult;
	}

    // Initially reset the wrapping gaps and the presence of a line break
    PRS.Reset_Ranges();

    if (false !== bFirstRecalculate)
    {
        PRS.ResetMathRecalcInfo();
        PRS.Reset_MathRecalcInfo();
		PRS.SaveFootnotesInfo();
    }
	else
	{
		PRS.LoadFootnotesInfo();
	}

    var RecalcResult;
    while (true)
    {
        PRS.Line = CurLine;
        PRS.RecalcResult = recalcresult_NextLine;
        let complexFieldState = PRS.ComplexFields.getState();

        this.private_RecalculateLine(CurLine, CurPage, PRS, ParaPr);

        RecalcResult = PRS.RecalcResult;

        if (RecalcResult & recalcresult_NextLine)
		{
			// We get into this branch if the line was recalculated in the normal mode and we can proceed to the next one.
			CurLine++;

			PRS.Reset_Ranges();
			PRS.Reset_RunRecalcInfo();
			PRS.Reset_MathRecalcInfo();
		}
		else if (RecalcResult & recalcresult_ParaMath)
		{
			// We get into this branch if a non-inline formula needs to be recalculated from the start again
			CurLine = PRS.resetToMathFirstLine();
			PRS.Reset_RunRecalcInfo();
		}
        else if (RecalcResult & recalcresult_CurLine)
        {
            // We get into this branch if we need to recalculate this line again. This happens
            // when floating objects appear relative to which wrapping must be done.
            // In this case we do nothing, since the line number does not change, and the new wrapping segments
            // were filled in during the last unsuccessful calculation.

            PRS.Restore_RunRecalcInfo();
			PRS.ComplexFields.setState(complexFieldState);
        }
        else if (RecalcResult & recalcresult_NextElement || RecalcResult & recalcresult_NextPage)
        {
            // We get into this branch if we have reached the end of the page or the end of the paragraph. We just exit
            // the loop.
            break;
        }
        else if (RecalcResult & recalcresult_CurPagePara)
        {
            // We get into this branch if a picture was encountered in the paragraph that is located below this
            // paragraph, and this paragraph can be recalculated again.
            RecalcResult = this.private_RecalculatePageInternal(PRS, CurPage, false);
            break;
        }
        else //if (RecalcResult & recalcresult_CurPage || RecalcResult & recalcresult_PrevPage)
        {
            // We get into this branch if something was encountered in our paragraph because of which
            // this page or the previous page must be recalculated. Therefore we can do nothing further, but report
            // this to the upper class.
            return RecalcResult;
        }
    }

    //-------------------------------------------------------------------------------------------------------------
    // Get some information for the next page (for example unclosed comments)
    //-------------------------------------------------------------------------------------------------------------
    this.Recalculate_PageEndInfo(PRS, CurPage);

    return RecalcResult;
};

Paragraph.prototype.private_RecalculatePageKeepNext = function(CurPage, PRS, paraPr)
{
	if (paraPr.PageBreakBefore)
		return true;
	
	let recalcResult = this.RecalculateKeepNext(CurPage);
	if (recalcresult_NextElement !== recalcResult)
	{
		PRS.RecalcResult = recalcResult;
		return false;
	}
	
	return true;
};

Paragraph.prototype.private_RecalculatePageXY          = function(CurLine, CurPage, PRS, ParaPr)
{
    // If this is the first page of the paragraph (CurPage = 0), then we must use the coordinates that were
    // given to us from above, and if it is not the first, then we must request the coordinates from the parent class.
    // TODO: Here the case when a frame is moved to a new page is handled separately, i.e. the page starts
    //       right with the frame. It would be better not to split the frame into pages in this situation, but just to start a new page
    //       with it at the DocumentContent level.

    var XStart, YStart, XLimit, YLimit, oFramePr;
	if (0 === CurPage || ((oFramePr = this.Get_FramePr()) && !oFramePr.IsInline() && this.LogicDocument === this.Parent))
    {
        XStart = this.X;
        YStart = this.Y;
        XLimit = this.XLimit;
        YLimit = this.YLimit;
    }
    else
    {
        var PageStart = this.GetPageContentFrame(CurPage);

        XStart = PageStart.X;
        YStart = PageStart.Y;
        XLimit = PageStart.XLimit;
        YLimit = PageStart.YLimit;
    }

    PRS.XStart = XStart;
    PRS.YStart = YStart;
    PRS.XLimit = XLimit;// - ParaPr.Ind.Right;
    PRS.YLimit = YLimit;
    PRS.Y      = YStart;

    this.Pages.length   = CurPage + 1;
    this.Pages[CurPage] = new CParaPage(XStart, YStart, XLimit, YLimit, CurLine);
};

Paragraph.prototype.private_RecalculatePageBreak       = function(CurLine, CurPage, PRS, ParaPr)
{
	// For empty paragraphs with a section break we do not do a page break
	if (undefined !== this.Get_SectionPr() && true === this.IsEmpty())
		return true;

	let logicDocument = this.GetLogicDocument();
	
	var isParentDocument = this.Parent instanceof CDocument;
	var isParentBlockSdt = this.Parent instanceof CDocumentContent
		&& this.Parent.Parent instanceof CBlockLevelSdt
		&& PRS.GetTopDocument() instanceof CDocument
		&& !PRS.IsInTable();

    if (isParentDocument || isParentBlockSdt)
    {
        // Start the paragraph on a new page
        var PageRelative = this.GetRelativePage(CurPage) - this.GetRelativeStartPage();
        if (0 === PageRelative && true === ParaPr.PageBreakBefore)
        {
            // If this is the first element of the document or section, then it need not be started on a new page.
            // Except for the case when we have a section break on the current page. Also we do not add a page break for
            // the special empty paragraph with a section break.

            var bNeedPageBreak = true;

			var Prev = this.Get_DocumentPrev();
			if (!Prev && isParentBlockSdt)
			{
				var oSdt = this.Parent.Parent;
				while (oSdt instanceof CBlockLevelSdt)
				{
					Prev = oSdt.Get_DocumentPrev();
					if (Prev)
						break;

					if (oSdt.Parent instanceof CDocumentContent && oSdt.Parent.Parent instanceof CBlockLevelSdt)
						oSdt = oSdt.Parent.Parent;
					else
						oSdt = null;
				}
			}

			while (Prev && (Prev instanceof CBlockLevelSdt))
				Prev = Prev.GetLastElement();

            if ((true === this.IsEmpty() && undefined !== this.Get_SectionPr()) || null === Prev)
            {
                bNeedPageBreak = false;
            }
            else if (this.Parent === this.LogicDocument && type_Paragraph === Prev.GetType() && undefined !== Prev.Get_SectionPr())
            {
				let prevSectPr = Prev.Get_SectionPr();
				let curSectPr  = logicDocument.GetSections().GetNextSectPr(prevSectPr);
				// A continuous section also starts on a new page when the page where the previous section ends has
				// footnotes (see CDocument.Recalculate_PageColumn)
                if (c_oAscSectionBreakType.Continuous !== curSectPr.Get_Type()
                    || true !== curSectPr.Compare_PageSize(prevSectPr)
                    || !logicDocument.Footnotes.IsEmptyPage(Prev.GetAbsolutePage(Prev.GetPagesCount() - 1)))
                    bNeedPageBreak = false;
            }

            if (true === bNeedPageBreak)
            {
                // Add a page break
                this.Pages[CurPage].Set_EndLine(CurLine - 1);

                if (0 === CurLine)
                    this.Lines[-1] = new CParaLine();

                PRS.RecalcResult = recalcresult_NextPage | recalcresultflags_Column;
                return false;
            }
        }
        else if (isParentDocument && true === this.Parent.RecalcInfo.Check_KeepNext(this) && 0 === CurPage && null != this.Get_DocumentPrev())
        {
            this.Pages[CurPage].Set_EndLine( CurLine - 1 );
            if ( 0 === CurLine )
                this.Lines[-1] = new CParaLine( 0 );

            PRS.RecalcResult = recalcresult_NextPage;
            return false;
        }
        else if (true === this.Is_Inline()) // The Flow case is handled in Document.js
        {
            // Check PageBreak and ColumnBreak in the previous line
            var isPageBreakOnPrevLine   = false;
            var isColumnBreakOnPrevLine = false;

            var PrevElement = this.Get_DocumentPrev();
            if (!PrevElement && isParentBlockSdt)
			{
				var oSdt = this.Parent.Parent;
				while (oSdt instanceof CBlockLevelSdt)
				{
					PrevElement = oSdt.Get_DocumentPrev();
					if (PrevElement)
						break;

					if (oSdt.Parent instanceof CDocumentContent && oSdt.Parent.Parent instanceof CBlockLevelSdt)
						oSdt = oSdt.Parent.Parent;
					else
						oSdt = null;
				}
			}

			while (PrevElement && (PrevElement instanceof CBlockLevelSdt))
				PrevElement = PrevElement.GetLastElement();

			var oFootnotes = this.LogicDocument ? this.LogicDocument.Footnotes : null;
			if (null !== PrevElement && type_Paragraph === PrevElement.Get_Type() && true === PrevElement.Is_Empty() && undefined !== PrevElement.Get_SectionPr())
			{
				let prevSectPr = PrevElement.Get_SectionPr();
				let curSectPr  = logicDocument.GetSections().GetNextSectPr(prevSectPr);
				if (c_oAscSectionBreakType.Continuous === curSectPr.Get_Type() && true === curSectPr.Compare_PageSize(prevSectPr) && oFootnotes && oFootnotes.IsEmptyPage(PrevElement.GetAbsolutePage(PrevElement.GetPagesCount() - 1)))
					PrevElement = PrevElement.Get_DocumentPrev();
			}

			if (0 !== CurPage && true !== this.Check_EmptyPages(CurPage - 1))
			{
				var EndLine = this.Pages[CurPage - 1].EndLine;
				if (-1 !== EndLine && this.Lines[EndLine].Info & paralineinfo_BreakRealPage)
					isPageBreakOnPrevLine = true;
			}
			else if (null !== PrevElement && type_Paragraph === PrevElement.Get_Type())
			{
				var bNeedPageBreak = true;
				if (type_Paragraph === PrevElement.GetType() && undefined !== PrevElement.Get_SectionPr())
				{
					let prevSectPr = PrevElement.Get_SectionPr();
					let curSectPr  = logicDocument.GetSections().GetNextSectPr(prevSectPr);
					if (c_oAscSectionBreakType.Continuous !== curSectPr.Get_Type() || true !== curSectPr.Compare_PageSize(prevSectPr) || (oFootnotes && !oFootnotes.IsEmptyPage(PrevElement.GetAbsolutePage(PrevElement.GetPagesCount() - 1))))
						bNeedPageBreak = false;
				}

				if (true === bNeedPageBreak)
				{
					var EndLine = PrevElement.Pages[PrevElement.Pages.length - 1].EndLine;
					if (-1 !== EndLine && PrevElement.Lines[EndLine].Info & paralineinfo_BreakRealPage)
						isPageBreakOnPrevLine = true;
				}
			}

            // We do not handle ColumnBreak for the case CurPage > 0 here, since it works automatically
            if (0 === CurPage && null !== PrevElement && type_Paragraph === PrevElement.Get_Type())
            {
                var EndLine = PrevElement.Pages[PrevElement.Pages.length - 1].EndLine;
                if (-1 !== EndLine && !(PrevElement.Lines[EndLine].Info & paralineinfo_BreakRealPage) && PrevElement.Lines[EndLine].Info & paralineinfo_BreakPage)
                    isColumnBreakOnPrevLine = true;
            }

            // Here we use GetAbsoluteColumn, and not that of the current class, since we get into this branch only if
			// the upper DocContent is the document and if not in a table
            if ((true === isPageBreakOnPrevLine && (0 !== this.GetAbsoluteColumn(CurPage) || (0 === CurPage && null !== PrevElement)))
                || (true === isColumnBreakOnPrevLine && 0 === CurPage))
            {
                this.Pages[CurPage].Set_EndLine(CurLine - 1);

                if (0 === CurLine)
                    this.Lines[-1] = new CParaLine();

                PRS.RecalcResult = recalcresult_NextPage | recalcresultflags_Column;
                return false;
            }
        }
    }

    return true;
};

Paragraph.prototype.private_RecalculateLine            = function(CurLine, CurPage, PRS, ParaPr)
{
    // When recalculating any line we update these fields
    this.ParaEnd.Line  = -1;
    this.ParaEnd.Range = -1;

    //-------------------------------------------------------------------------------------------------------------
    // 1. Add a new line to the paragraph
    //-------------------------------------------------------------------------------------------------------------
    this.Lines.length   = CurLine + 1;
    this.Lines[CurLine] = new CParaLine();
	this.Lines[CurLine].CF = PRS.ComplexFields.getState();

    //-------------------------------------------------------------------------------------------------------------
    // 2. Check whether this line is a widow
    //-------------------------------------------------------------------------------------------------------------
    if (false === this.private_RecalculateLineWidow(CurLine, CurPage, PRS, ParaPr))
        return;

    //-------------------------------------------------------------------------------------------------------------
    // 3. Fill the line with wrapping segments
    //-------------------------------------------------------------------------------------------------------------
    this.private_RecalculateLineFillRanges(CurLine, CurPage, PRS, ParaPr);

    //-------------------------------------------------------------------------------------------------------------
    // 4. Recalculate the segments of this line
    //-------------------------------------------------------------------------------------------------------------
    if (false === this.private_RecalculateLineRanges(CurLine, CurPage, PRS, ParaPr))
        return;

    //-------------------------------------------------------------------------------------------------------------
    // 5. Fill in the information about the line
    //-------------------------------------------------------------------------------------------------------------
    this.private_RecalculateLineInfo(CurLine, CurPage, PRS, ParaPr);

    //-------------------------------------------------------------------------------------------------------------
    // 6. Recalculate the metrics of this line
    //-------------------------------------------------------------------------------------------------------------
    this.private_RecalculateLineMetrics(CurLine, CurPage, PRS, ParaPr);

    //-------------------------------------------------------------------------------------------------------------
    // 7. Calculate the line height, as well as the position of the top and bottom borders
    //-------------------------------------------------------------------------------------------------------------
    this.private_RecalculateLinePosition(CurLine, CurPage, PRS, ParaPr);

    //-------------------------------------------------------------------------------------------------------------
    // 8. Check whether this line has reached the end of the page
    //-------------------------------------------------------------------------------------------------------------
    if (false === this.private_RecalculateLineBottomBound(CurLine, CurPage, PRS, ParaPr))
        return;

    //-------------------------------------------------------------------------------------------------------------
    // 9. Check the wrapping of this line relative to floating objects
    //-------------------------------------------------------------------------------------------------------------
    if (false === this.private_RecalculateLineCheckRanges(CurLine, CurPage, PRS, ParaPr))
        return;

    //-------------------------------------------------------------------------------------------------------------
    // 10. Set the vertical shift of this line
    //-------------------------------------------------------------------------------------------------------------
    this.private_RecalculateLineBaseLine(CurLine, CurPage, PRS, ParaPr);

    //-------------------------------------------------------------------------------------------------------------
    // 11. Check whether the whole line has shifted because of wrapping
    //-------------------------------------------------------------------------------------------------------------
    if (false === this.private_RecalculateLineCheckRangeY(CurLine, CurPage, PRS, ParaPr))
        return;

    //-------------------------------------------------------------------------------------------------------------
    // 12. Recalculate the shifts of elements inside the paragraph and the visible widths of spaces, depending on align.
    //-------------------------------------------------------------------------------------------------------------
    if (!(this.private_RecalculateLineAlign(CurLine, CurPage, PRS, ParaPr, false) & recalcresult_NextElement))
        return;

    //-------------------------------------------------------------------------------------------------------------
    // 13. Final checks
    //-------------------------------------------------------------------------------------------------------------
    if (false === this.private_RecalculateLineEnd(CurLine, CurPage, PRS, ParaPr))
        return;

    //-------------------------------------------------------------------------------------------------------------
    // 14. Check the final checks
    //-------------------------------------------------------------------------------------------------------------
    if (false === this.private_RecalculateLineCheckFootnotes(CurLine, CurPage, PRS, ParaPr))
        return;

    //-------------------------------------------------------------------------------------------------------------
    // 15. Register the endnotes on the page
    //-------------------------------------------------------------------------------------------------------------
    this.private_RecalculateLineCheckEndnotes(CurLine, CurPage, PRS, ParaPr);
};

Paragraph.prototype.private_RecalculateLineWidow       = function(CurLine, CurPage, PRS, ParaPr)
{
    // Widow lines are handled only inside the main document
    if ( this.Parent instanceof CDocument && true === this.Parent.RecalcInfo.Check_WidowControl(this, CurLine) )
    {
        this.Parent.RecalcInfo.Need_ResetWidowControl();

        this.Pages[CurPage].Set_EndLine(CurLine - 1);
        if (0 === CurLine)
        {
            this.Lines[-1] = new CParaLine(0);
        }

        PRS.RecalcResult = recalcresult_NextPage | recalcresultflags_Column;
        return false;
    }

    return true;
};

Paragraph.prototype.private_RecalculateLineFillRanges  = function(CurLine, CurPage, PRS, paraPr)
{
    this.Lines[CurLine].Info = 0;

    // The Ranges and RangesCount parameters are not reset here, they are set above
    var Ranges      = PRS.Ranges;
    var RangesCount = PRS.RangesCount;

    // Reset the PRS parameters for the line
    PRS.Reset_Line();

    // Check whether FirstLine needs to be taken into account in this line (since it is not always the first line that it must be)
    var UseFirstLine = true;
    for ( var TempCurLine = CurLine - 1; TempCurLine >= 0; TempCurLine-- )
    {
        var TempInfo = this.Lines[TempCurLine].Info;
        if (!(TempInfo & paralineinfo_BreakPage) || !(TempInfo & paralineinfo_Empty))
        {
            UseFirstLine = false;
            break;
        }
    }

    // Check a non-inline formula in the first line
    if (0 === CurLine && true === UseFirstLine)
    {
        var CurPos = 0;
        var Count = this.Content.length;
        while (CurPos < Count)
        {
            if (true === this.CheckMathPara(CurPos))
            {
                UseFirstLine = false;
                break;
            }
            else if (true !== this.Content[CurPos].Is_Empty())
            {
                break;
            }

            CurPos++;
        }
    }

    PRS.UseFirstLine = UseFirstLine;
	
	// Fill the line with wrapping segments. Set the initial shifts for the segments. Start of the gap = end of the cut-out gap
	this.Lines[CurLine].Reset();
	if (paraPr.Bidi)
	{
		let xStart = PRS.XStart + paraPr.Ind.Right;
		
		let x0 = RangesCount > 0 ? Ranges[Ranges.length - 1].X1 : xStart;
		let x1 = (UseFirstLine ? PRS.XLimit - paraPr.Ind.Left - paraPr.Ind.FirstLine : PRS.XLimit - paraPr.Ind.Left);
		this.Lines[CurLine].addRange(x0, x1);
		for (let rangeIndex = Ranges.length - 1; rangeIndex >= 0; --rangeIndex)
		{
			x0 = rangeIndex > 0 ? Ranges[rangeIndex - 1].X1 : xStart;
			x1 = Ranges[rangeIndex].X0;
			this.Lines[CurLine].addRange(x0, x1);
		}

	}
	else
	{
		let xLimit = PRS.XLimit - paraPr.Ind.Right;
		
		let x0 = (UseFirstLine ? PRS.XStart + paraPr.Ind.Left + paraPr.Ind.FirstLine : PRS.XStart + paraPr.Ind.Left);
		let x1 = RangesCount > 0 ? Ranges[0].X0 : xLimit;
		this.Lines[CurLine].addRange(x0, x1);
		for (let rangeIndex = 1, rangeCount = Ranges.length; rangeIndex <= rangeCount; ++rangeIndex)
		{
			x0 = Ranges[rangeIndex - 1].X1
			x1 = rangeIndex === RangesCount ? xLimit : Ranges[rangeIndex].X0;
			this.Lines[CurLine].addRange(x0, x1);
		}
	}

    if (true === PRS.RangeY)
    {
        PRS.RangeY = false;
        this.Lines[CurLine].Info |= paralineinfo_RangeY;
    }
};

Paragraph.prototype.private_RecalculateLineRanges      = function(CurLine, CurPage, PRS, ParaPr)
{
    var RangesCount = PRS.RangesCount;
    var CurRange = 0;
    while ( CurRange <= RangesCount )
    {
        PRS.Range = CurRange;
        this.private_RecalculateRange(CurRange, CurLine, CurPage, RangesCount, PRS, ParaPr);

        if (PRS.isForceLineBreak())
        {
            // Since we exit the loop early, we need to delete the extra wrapping segments
            this.Lines[CurLine].Ranges.length = CurRange + 1;
            break;
        }

        if ( -1 === this.ParaEnd.Line && true === PRS.End )
        {
            this.ParaEnd.Line  = CurLine;
            this.ParaEnd.Range = CurRange;
        }

        // This can happen if we forcibly move an autoshape to the next page
        if (PRS.RecalcResult & recalcresult_NextPage || PRS.RecalcResult & recalcresult_ParaMath || PRS.RecalcResult & recalcresult_CurLine || PRS.RecalcResult & recalcresult_CurPagePara)
            return false;

        CurRange++;
    }

    return true;
};

Paragraph.prototype.private_RecalculateLineInfo        = function(CurLine, CurPage, PRS, ParaPr)
{
    if (true === PRS.BreakPageLine)
        this.Lines[CurLine].Info |= paralineinfo_BreakPage;

    if (true === PRS.BreakRealPageLine)
        this.Lines[CurLine].Info |= paralineinfo_BreakRealPage;

    if (true === PRS.EmptyLine)
        this.Lines[CurLine].Info |= paralineinfo_Empty;

    if (true === PRS.End)
        this.Lines[CurLine].Info |= paralineinfo_End;

    if (true === PRS.BadLeftTab)
        this.Lines[CurLine].Info |= paralineinfo_BadLeftTab;

    if (PRS.GetFootnoteReferencesCount(null, true) > 0 || PRS.GetEndnoteReferenceCount() > 0)
    	this.Lines[CurLine].Info |= paralineinfo_Notes;

    if (true === PRS.TextOnLine)
    	this.Lines[CurLine].Info |= paralineinfo_TextOnLine;

    if (true === PRS.BreakLine)
    	this.Lines[CurLine].Info |= paralineinfo_BreakLine;

	if (PRS.LongWord)
		this.Lines[CurLine].Info |= paralineinfo_LongWord;
	
	if (PRS.LastHyphenItem)
		this.Lines[CurLine].Info |= paralineinfo_AutoHyphen;
};

Paragraph.prototype.private_RecalculateLineMetrics     = function(CurLine, CurPage, PRS, ParaPr)
{
    var Line = this.Lines[CurLine];
    var RangesCount = Line.Ranges.length;

    for (var CurRange = 0; CurRange < RangesCount; CurRange++)
    {
        var Range = Line.Ranges[CurRange];

        var StartPos = Range.StartPos;
        var EndPos   = Range.EndPos;

        for (var Pos = StartPos; Pos <= EndPos; Pos++)
        {
            this.Content[Pos].Recalculate_LineMetrics(PRS, ParaPr, CurLine, CurRange);
        }
    }

    // The line is empty, a non-zero height must be set for it. We do as Word does, set the height by the size of
    // the text on which this line ended.
    if ( true === PRS.EmptyLine || (PRS.LineAscent < 0.001 && PRS.LineDescent < 0.001) || (true === PRS.End && true !== PRS.TextOnLine))
	{
		let useParaEnd = true;
		if (true !== PRS.End)
		{
			let lastRange = this.Lines[CurLine].Ranges.length - 1;
			let lastItem  = this.Content[this.Lines[CurLine].Ranges[lastRange].EndPos];
			let lastRun   = lastItem.Get_LastRunInRange(CurLine, lastRange);
			if (lastRun && lastRun instanceof AscWord.CRun)
			{
				let metrics = lastRun.getTextMetrics(true);
				
				let textDescent = metrics.Descent;
				let textAscent  = metrics.Ascent + metrics.LineGap;
				let textAscent2 = metrics.Ascent;
				
				if (PRS.LineTextAscent < textAscent)
					PRS.LineTextAscent = textAscent;
				
				if (PRS.LineTextAscent2 < textAscent2)
					PRS.LineTextAscent2 = textAscent2;
				
				if (PRS.LineTextDescent < textDescent)
					PRS.LineTextDescent = textDescent;
				
				if (PRS.LineAscent < textAscent)
					PRS.LineAscent = textAscent;
				
				if (PRS.LineDescent < textDescent)
					PRS.LineDescent = textDescent;
				
				useParaEnd = false;
			}
		}
		
		if (useParaEnd || (PRS.LineAscent < 0.001 && PRS.LineDescent < 0.001))
		{
			let oTextPr  = this.GetParaEndCompiledPr();
			let oMetrics = oTextPr.GetTextMetrics(oTextPr.CS || oTextPr.RTL ? AscWord.fontslot_CS : AscWord.fontslot_ASCII, this.GetTheme());

			let EndTextDescent = oMetrics.Descent;
			let EndTextAscent  = oMetrics.Ascent + oMetrics.LineGap;
			let EndTextAscent2 = oMetrics.Ascent;

			PRS.LineTextAscent  = EndTextAscent;
			PRS.LineTextAscent2 = EndTextAscent2;
			PRS.LineTextDescent = EndTextDescent;

			if (PRS.LineAscent < EndTextAscent)
				PRS.LineAscent = EndTextAscent;

			if (PRS.LineDescent < EndTextDescent)
				PRS.LineDescent = EndTextDescent;
		}
	}

    // Calculate the line metrics
    this.Lines[CurLine].Metrics.Update( PRS.LineTextAscent, PRS.LineTextAscent2, PRS.LineTextDescent, PRS.LineAscent, PRS.LineDescent, ParaPr );

	if (true === PRS.End && true !== PRS.EmptyLine && true !== PRS.TextOnLine && Math.abs(this.Lines[CurLine].Metrics.Descent - this.Lines[CurLine].Metrics.TextDescent) < 0.001)
		this.Lines[CurLine].Metrics.Descent = 0;

	this.private_HideLineInReview(CurLine);
};
/**
 * Hidden paragraph in the editable final view: the line takes no height
 * @param {number} curLine
 */
Paragraph.prototype.private_HideLineInReview = function(curLine)
{
	if (!this.IsHiddenInReview())
		return;

	let metrics = this.Lines[curLine].Metrics;
	metrics.Ascent      = 0;
	metrics.Descent     = 0;
	metrics.TextAscent  = 0;
	metrics.TextAscent2 = 0;
	metrics.TextDescent = 0;
	metrics.LineGap     = 0;
};

Paragraph.prototype.private_RecalculateLinePosition    = function(CurLine, CurPage, PRS, ParaPr)
{
	// Important: the Border.Space value is always taken into account, even when Border.Value = none, while
	//        Border.Size already depends on Border.Value

    var BaseLineOffset = 0;
    if (CurLine === this.Pages[CurPage].FirstLine)
    {
    	var oForm = null;
    	if (this.IsInFixedForm() && (oForm = this.GetInnerForm()) && oForm.IsMultiLineForm() && oForm.IsTextForm())
		{
			var oRun = oForm.GetElement(0);
			if (oRun && oRun instanceof ParaRun)
			{
				// The Adobe variant of the first line indent for multiline forms
				var oTextPr = oRun.Get_CompiledTextPr(false);
				g_oTextMeasurer.SetTextPr(oTextPr, this.GetTheme());
				g_oTextMeasurer.SetFontSlot(AscWord.fontslot_ASCII, 1);
				var oLimits = g_oTextMeasurer.GetLimitsY();
				var nBBoxH  = oLimits.max - oLimits.min + 2 * 25.4 / 72;

				if (this.Lines[CurLine].Metrics.Ascent < nBBoxH)
					this.Lines[CurLine].Metrics.Ascent = nBBoxH;
			}
		}

    	BaseLineOffset = this.Lines[CurLine].Metrics.Ascent;

        if (this.Check_FirstPage(CurPage, true))
		{
			// Add the distance to the paragraph (Pr.Spacing.Before)
			if (this.private_CheckNeedBeforeSpacing(CurPage, PRS.Parent, PRS.GetPageAbs(), ParaPr))
				BaseLineOffset += ParaPr.Spacing.Before;

			// Add the thickness of the paragraph border (if a border is set)
			if ((true === ParaPr.Brd.First || 1 === CurPage))
			{
				BaseLineOffset += ParaPr.Brd.Top.Space;
				if (border_Single === ParaPr.Brd.Top.Value)
					BaseLineOffset += ParaPr.Brd.Top.Size;
			}
			else if (false === ParaPr.Brd.First)
			{
				BaseLineOffset += ParaPr.Brd.Between.Space;
				if (border_Single === ParaPr.Brd.Between.Value)
					BaseLineOffset += ParaPr.Brd.Between.Size;
			}
		}

        PRS.BaseLineOffset = BaseLineOffset;
    }
    else
	{
		if (this.Lines[CurLine].Info & paralineinfo_RangeY)
			PRS.BaseLineOffset = this.Lines[CurLine].Metrics.Ascent;
		else
			BaseLineOffset = PRS.BaseLineOffset;
	}

    var Top, Bottom;
    var Top2, Bottom2; // top and bottom without Pr.Spacing

    var PrevBottom = this.Pages[CurPage].Bounds.Bottom;

    if (this.Lines[CurLine].Info & paralineinfo_RangeY)
    {
        Top  = PRS.Y;
        Top2 = PRS.Y;

        if (CurLine === this.Pages[CurPage].FirstLine && this.Check_FirstPage(CurPage, true))
		{
			if (this.private_CheckNeedBeforeSpacing(CurPage, PRS.Parent, PRS.GetPageAbs(), ParaPr))
			{
				Top2    = Top + ParaPr.Spacing.Before;
				Bottom2 = Top + ParaPr.Spacing.Before + this.Lines[0].Metrics.Ascent + this.Lines[0].Metrics.Descent;

				if (true === ParaPr.Brd.First)
				{
					Top2 += ParaPr.Brd.Top.Space;
					Bottom2 += ParaPr.Brd.Top.Space;
					if (border_Single === ParaPr.Brd.Top.Value)
					{
						Top2 += ParaPr.Brd.Top.Size;
						Bottom2 += ParaPr.Brd.Top.Size;
					}
				}
				else if (false === ParaPr.Brd.First)
				{
					Top2 += ParaPr.Brd.Between.Space;
					Bottom2 += ParaPr.Brd.Between.Space;

					if (border_Single === ParaPr.Brd.Between.Value)
					{
						Top2 += ParaPr.Brd.Between.Size;
						Bottom2 += ParaPr.Brd.Between.Size;
					}
				}
			}
			else
			{
				// The paragraph starts on a new page
				Bottom2 = Top + this.Lines[0].Metrics.Ascent + this.Lines[0].Metrics.Descent;

				Top2 += ParaPr.Brd.Top.Space;
				Bottom2 += ParaPr.Brd.Top.Space;

				if (border_Single === ParaPr.Brd.Top.Value)
				{
					Top2 += ParaPr.Brd.Top.Size;
					Bottom2 += ParaPr.Brd.Top.Size;
				}
			}
		}
        else
        {
            Bottom2 = Top + this.Lines[CurLine].Metrics.Ascent + this.Lines[CurLine].Metrics.Descent;
        }
    }
    else
	{
		if (CurLine !== this.Pages[CurPage].FirstLine || !this.Check_FirstPage(CurPage, true))
		{
			if (CurLine !== this.Pages[CurPage].FirstLine)
			{
				Top     = PRS.Y + BaseLineOffset + this.Lines[CurLine - 1].Metrics.Descent + this.Lines[CurLine - 1].Metrics.LineGap;
				Top2    = Top;
				Bottom2 = Top + this.Lines[CurLine].Metrics.Ascent + this.Lines[CurLine].Metrics.Descent;
			}
			else
			{
				Top     = this.Pages[CurPage].Y;
				Top2    = Top;
				Bottom2 = Top + this.Lines[CurLine].Metrics.Ascent + this.Lines[CurLine].Metrics.Descent;
			}
		}
		else
		{
			Top  = PRS.Y;
			Top2 = PRS.Y;

			if (this.private_CheckNeedBeforeSpacing(CurPage, PRS.Parent, PRS.GetPageAbs(), ParaPr))
			{
				Top2    = Top + ParaPr.Spacing.Before;
				Bottom2 = Top + ParaPr.Spacing.Before + this.Lines[CurLine].Metrics.Ascent + this.Lines[CurLine].Metrics.Descent;

				if (true === ParaPr.Brd.First)
				{
					Top2 += ParaPr.Brd.Top.Space;
					Bottom2 += ParaPr.Brd.Top.Space;

					if (border_Single === ParaPr.Brd.Top.Value)
					{
						Top2 += ParaPr.Brd.Top.Size;
						Bottom2 += ParaPr.Brd.Top.Size;
					}
				}
				else if (false === ParaPr.Brd.First)
				{
					Top2 += ParaPr.Brd.Between.Space;
					Bottom2 += ParaPr.Brd.Between.Space;

					if (border_Single === ParaPr.Brd.Between.Value)
					{
						Top2 += ParaPr.Brd.Between.Size;
						Bottom2 += ParaPr.Brd.Between.Size;
					}
				}
			}
			else
			{
				// The paragraph starts on a new page
				Bottom2 = Top + this.Lines[CurLine].Metrics.Ascent + this.Lines[CurLine].Metrics.Descent;

				Top2 += ParaPr.Brd.Top.Space;
				Bottom2 += ParaPr.Brd.Top.Space;

				if (border_Single === ParaPr.Brd.Top.Value)
				{
					Top2 += ParaPr.Brd.Top.Size;
					Bottom2 += ParaPr.Brd.Top.Size;
				}
			}
		}
	}

    Bottom  = Bottom2;
    Bottom += this.Lines[CurLine].Metrics.LineGap;
	
	if (this.Lines[CurLine].Metrics.LineGap < 0)
		Bottom2 += this.Lines[CurLine].Metrics.LineGap;

    // If this line is the last one, then adjust the bottom border
    if ( true === PRS.End )
	{
		Bottom += ParaPr.Spacing.After;

		// If the bottom border is Between, then it is taken into account in the next paragraph
		if (true === ParaPr.Brd.Last)
		{
			Bottom += ParaPr.Brd.Bottom.Space;

			if (border_Single === ParaPr.Brd.Bottom.Value)
				Bottom += ParaPr.Brd.Bottom.Size;
		}
		else
		{
			Bottom += ParaPr.Brd.Between.Space;
		}

		// TODO: Here we need to make a YLimit correction taking footnotes into account. Need to figure out why this.YLimit is used here at all
		// instead of Page.YLimit

		if (!this.Parent.IsCalculatingContinuousSectionBottomLine() && false === this.IsTableCellContent() && Bottom > this.YLimit && Bottom - this.YLimit <= ParaPr.Spacing.After)
			Bottom = this.YLimit;
	}

	this.Lines[CurLine].Top    = Top    - this.Pages[CurPage].Y;
	this.Lines[CurLine].Bottom = Bottom - this.Pages[CurPage].Y;

	// In MSWord versions 14 and below an empty line with a column break has no height
	// Note that we leave the line borders correct
	if (PRS.getCompatibilityMode() <= AscCommon.document_compatibility_mode_Word14
		&& this.Lines[CurLine].Info & paralineinfo_BreakPage
		&& this.Lines[CurLine].Info & paralineinfo_Empty
		&& !(this.Lines[CurLine].Info & paralineinfo_BreakRealPage))
	{
		Bottom  = Top;
		Top2    = Top;
		Bottom2 = Top;
	}

	// We save the top border only for the first line of this page
    if (CurLine === this.Pages[CurPage].FirstLine && !(this.Lines[CurLine].Info & paralineinfo_RangeY))
        this.Pages[CurPage].Bounds.Top = Top;

    this.Pages[CurPage].Bounds.Bottom = Bottom;

    PRS.LineTop        = AscCommon.CorrectMMToTwips(Top);
    PRS.LineBottom     = AscCommon.CorrectMMToTwips(Bottom);
    PRS.LineTop2       = AscCommon.CorrectMMToTwips(Top2);
    PRS.LineBottom2    = AscCommon.CorrectMMToTwips(Bottom2);
    PRS.LinePrevBottom = AscCommon.CorrectMMToTwips(PrevBottom);
};

Paragraph.prototype.private_RecalculateLineBottomBound = function(CurLine, CurPage, PRS, ParaPr)
{
    var Top     = PRS.LineTop;
    var Bottom2 = PRS.LineBottom2;

    // In a cell the page break happens at the bottom border, i.e. taking Spacing.After and the border into account
    if ( true === this.IsTableCellContent() )
        Bottom2 = PRS.LineBottom;

    // We break the line by PageBreak. If there is nothing in the line except PageBreak, and this is not the end of the paragraph, then we do not need to check the line height and wrapping.
    var LineInfo = this.Lines[CurLine].Info;
    var BreakPageLineEmpty = (LineInfo & paralineinfo_BreakPage && LineInfo & paralineinfo_Empty && !(LineInfo & paralineinfo_End) ? true : false);
    PRS.BreakPageLineEmpty = BreakPageLineEmpty;

    var RealCurPage = this.GetRelativePage(CurPage) - this.GetRelativeStartPage();

    var YLimit = PRS.YLimit;
    var oTopDocument = PRS.TopDocument;
	var bNoFootnotes = true;
	if (oTopDocument instanceof CDocument)
	{
		// bNoFootnotes - means whether there is a footnote in this column or not
		var nHeight =  oTopDocument.Footnotes.GetHeight(PRS.PageAbs, PRS.ColumnAbs);
		if (nHeight > 0.001)
		{
			bNoFootnotes = false;

			// In tables the border is resolved in its own way
			if (true !== PRS.IsInTable())
				YLimit -= nHeight;
		}
	}
    else if (oTopDocument instanceof CFootEndnote)
	{
		// bNoFootnotes - means whether this footnote is the first in the column or not. If it is not the first,
		// then if its first line of the first paragraph does not fit, a break must be done anyway
		var oController = oTopDocument.GetParent();
		if (oController instanceof CEndnotesController || !oController.IsEmptyPageColumn(PRS.PageAbs, PRS.ColumnAbs, oTopDocument.GetSectionIndex()))
			bNoFootnotes = false;
	}

    // First we check whether a page break needs to be done at this place
    // We do not do a break if this is the first line on a new page
    if (true === this.UseLimit()
		&& (Top > YLimit || Bottom2 > YLimit)
		&& (CurLine != this.Pages[CurPage].FirstLine
		|| false === bNoFootnotes
		|| (0 === RealCurPage && ((null != this.Get_DocumentPrev() && !this.Parent.IsElementStartOnNewPage(this.GetIndex()))
		|| (true === this.IsTableCellContent() && true !== this.Parent.IsTableFirstRowOnNewPage())
		|| (true === this.Parent.IsBlockLevelSdtContent() && true !== this.Parent.IsBlockLevelSdtFirstOnNewPage()))))
		&& false === BreakPageLineEmpty)
    {
		this.private_RecalculateMoveLineToNextPage(CurLine, CurPage, PRS, ParaPr);
		return false;
    }

    return true;
};

Paragraph.prototype.private_RecalculateLineCheckRanges = function(CurLine, CurPage, PRS, ParaPr)
{
    var Top     = PRS.LineTop;
    var Bottom  = PRS.LineBottom;
    var Top2    = PRS.LineTop2;
    var Bottom2 = PRS.LineBottom2;
	
	var Left  = this.Pages[CurPage].X;
	var Right = this.Pages[CurPage].XLimit;
	if (!PRS.MathNotInline)
	{
		if (ParaPr.Bidi)
		{
			Left += ParaPr.Ind.Right;
			Right -= PRS.UseFirstLine ? ParaPr.Ind.Left + ParaPr.Ind.FirstLine : ParaPr.Ind.Left;
		}
		else
		{
			Right -= ParaPr.Ind.Right;
			Left  += PRS.UseFirstLine ? ParaPr.Ind.Left + ParaPr.Ind.FirstLine : ParaPr.Ind.Left;
		}
	}

	var PageFields = null;
    if (this.bFromDocument && PRS.GetTopDocument() === this.LogicDocument && !PRS.IsInTable())
	{
		// A stub for the case when the paragraph lies in a CBlockLevelSdt
		PageFields = this.LogicDocument.GetColumnFields(this.GetAbsolutePage(CurPage), this.GetAbsoluteColumn(CurPage), this.GetAbsoluteSection(CurPage));
	}
	else
	{
		PageFields = this.Parent.GetColumnFields ? this.Parent.GetColumnFields(this.GetAbsolutePage(CurPage), this.GetAbsoluteColumn(CurPage), this.GetAbsoluteSection(CurPage)) : this.Parent.Get_PageFields(this.GetRelativePage(CurPage), this.Parent.IsHdrFtr());
	}

    var Ranges = PRS.Ranges;
    var Ranges2;

    for (var nIndex = 0, nCount = Ranges.length; nIndex < nCount; ++nIndex)
	{
		Ranges[nIndex].Y1 = AscCommon.CorrectMMToTwips(Ranges[nIndex].Y1);
	}

	if (PRS.getCompatibilityMode() >= AscCommon.document_compatibility_mode_Word15)
	{
		Bottom = Bottom2;
		Top2   = Top;
	}

    if ( true === this.Use_Wrap() )
        Ranges2 = this.Parent.CheckRange(Left, Top, Right, Bottom, Top2, Bottom2, PageFields.X, PageFields.XLimit, this.GetRelativePage(CurPage), true, PRS.MathNotInline);
    else
        Ranges2 = [];

    // Check whether the gaps matched. If they matched, then this line is calculated correctly, and we move on to
    // the next one, if not, then we calculate this line again, but with the new gaps.
    // Note that here a case is possible when Ranges2 is less than Ranges, this can happen on a repeated
    // calculation of a line. (After the first calculation we found out that Ranges < Ranges2, on a repeated calculation of the line, since
    // it became smaller, its calculated height could also have decreased, which means Ranges2 could have turned out
    // less than Ranges). In such a case a repeated recalculation need not be done, otherwise it will hang.
    if (-1 === FlowObjects_CompareRanges(Ranges, Ranges2) && true === FlowObjects_CheckInjection(Ranges, Ranges2) && false === PRS.BreakPageLineEmpty)
    {
        // Set the new wrapping segments and report that this line must be recalculated again
        PRS.Ranges       = Ranges2;
        PRS.RangesCount  = Ranges2.length;
        PRS.RecalcResult = recalcresult_CurLine;

        if (this.Lines[CurLine].Info & paralineinfo_RangeY)
            PRS.RangeY = true;

        return false;
    }

    return true;
};

Paragraph.prototype.private_RecalculateLineBaseLine    = function(CurLine, CurPage, PRS, ParaPr)
{
    if (this.Lines[CurLine].Info & paralineinfo_RangeY)
    {
        this.Lines[CurLine].Y = PRS.Y - this.Pages[CurPage].Y;
    }
    else
    {
        if (CurLine > 0)
        {
            // The first line on a page must not move
            if (CurLine != this.Pages[CurPage].FirstLine && ( true === PRS.End || true !== PRS.EmptyLine || PRS.RangesCount <= 0 || true === PRS.NewPage  ))
                PRS.Y += this.Lines[CurLine - 1].Metrics.Descent + this.Lines[CurLine - 1].Metrics.LineGap + this.Lines[CurLine].Metrics.Ascent;

            this.Lines[CurLine].Y = PRS.Y - this.Pages[CurPage].Y;
        }
        else
            this.Lines[0].Y = 0;
    }

    this.Lines[CurLine].Y += PRS.BaseLineOffset;
    if (this.Lines[CurLine].Metrics.LineGap < 0)
        this.Lines[CurLine].Y += this.Lines[CurLine].Metrics.LineGap;
};

Paragraph.prototype.private_RecalculateLineCheckRangeY = function(CurLine, CurPage, PRS, ParaPr)
{
    // This happens when after the recalculation of a Flow picture, the place to which it was anchored moved to
    // the next page.
    if (PRS.RecalcResult & recalcresult_NextPage)
        return false;

    // If the line is empty because we had wrapping, then we do not add a new line,
    // but just shift the current one lower.

	if (true === PRS.EmptyLine && true === PRS.bMathRangeY) // the needed PRS.Y is set in ParaMath
	{
		PRS.bMathRangeY = false;

		// Mark that this line is moved along Y because of wrapping
		PRS.RangeY = true;

		// Recalculate this line again
		PRS.Reset_Ranges();
		PRS.RecalcResult = recalcresult_CurLine;

		return false;
	}
    else if (true !== PRS.End && true === PRS.EmptyLine && PRS.RangesCount > 0)
    {
        // Find the top point of the wrapping objects (i.e. so that on the new calculation not only
        // this object, which ends higher than all, is taken into account)

        var Ranges = PRS.Ranges;

        var RangesMaxY = Ranges[0].Y1;
        for (var Index = 1; Index < Ranges.length; Index++)
        {
            if (RangesMaxY > Ranges[Index].Y1)
                RangesMaxY = Ranges[Index].Y1;
        }

        if (Math.abs(RangesMaxY - PRS.Y) < 0.001)
            PRS.Y = RangesMaxY + 1; // shift by 1 mm
        else
            PRS.Y = RangesMaxY + AscCommon.TwipsToMM(1) + 0.001; // Add 0.001 to get rid of the error margin

        // Mark that this line is moved along Y because of wrapping
        PRS.RangeY = true;

        // Recalculate this line again
        PRS.Reset_Ranges();
        PRS.RecalcResult = recalcresult_CurLine;

        return false;
    }

    return true;
};

Paragraph.prototype.private_RecalculateLineEnd         = function(CurLine, CurPage, PRS, ParaPr)
{
    if ( true === PRS.NewPage )
    {
        // If this is the last element of the paragraph, then we do not need to move the current paragraph
        // to a new page. We need to set the borders so that the next paragraph starts
        // on a new page.
        this.Pages[CurPage].Set_EndLine( CurLine );
        PRS.RecalcResult = recalcresult_NextPage;
        return false;
    }

    if (true !== PRS.End)
    {
		if (PRS.ForceNewPageAfter)
		{
			this.Pages[CurPage].Set_EndLine(CurLine);
			this.Pages[CurPage].Bounds.Bottom = AscWord.MAX_MM_VALUE;
			PRS.RecalcResult = recalcresult_NextPage;
			return false;
		}
        else if (PRS.ForceNewPage)
        {
            this.Pages[CurPage].Set_EndLine( CurLine - 1 );

            if ( 0 === CurLine )
                this.Lines[-1] = new CParaLine();

            PRS.RecalcResult = recalcresult_NextPage;
            return false;
        }
    }
    else
    {
		if (PRS.ForceNewPageAfter)
			this.Pages[CurPage].Bounds.Bottom = AscWord.MAX_MM_VALUE;
		
        // In the last line not all wrapping segments may be filled in. Delete the extra ones.
        if (PRS.Range < PRS.RangesCount)
            this.Lines[CurLine].Ranges.length = PRS.Range + 1;

        // Check the widow line
        if (true === ParaPr.WidowControl && CurLine === this.Pages[CurPage].StartLine && CurLine >= 1 && false === this.private_CheckSkipKeepLinesAndWidowControl(CurPage))
        {
            // Check whether BreakPage occurs in the previous line, if so, then we do not take WidowControl into account
            var BreakPagePrevLine = (this.Lines[CurLine - 1].Info & paralineinfo_BreakPage) | 0;

            if (this.Parent instanceof CDocument
                && true === this.Parent.RecalcInfo.Can_RecalcWidowControl()
                && 0 === BreakPagePrevLine
                && (1 === CurPage && null != this.Get_DocumentPrev())
                && this.Lines[CurLine - 1].Ranges.length <= 1)
            {
                var bBreakPageFromStart = false;
                for (var Index = 0, Count = this.Pages[CurPage - 1].Drawings.length; Index < Count; Index++)
                {
                    var Drawing = this.Pages[CurPage - 1].Drawings[Index];
                    var DrawingLine = Drawing.LineNum;

                    if (DrawingLine >= CurLine - 1)
                    {
                        bBreakPageFromStart = true;
                        break;
                    }
                }

                // If in the lines that we are moving there are pictures, or if we have 3 lines in the paragraph,
                // then we immediately start the paragraph on a new line
                if (true === bBreakPageFromStart || CurLine <= 2)
                {
                    CurLine = 0;
                    // We call this function to delete pictures from the previous page
                    this.Recalculate_Drawing_AddPageBreak(0, 0, true);
                }
                else
                    CurLine = CurLine - 1;

                this.Parent.RecalcInfo.Set_WidowControl(this, CurLine);
                PRS.RecalcResult = recalcresult_PrevPage | recalcresultflags_Column;
                return false;
            }
        }

        // If our numbering belongs to the paragraph end mark, then in such a
        // situation we do not draw the numbering for such a paragraph.
        if (para_End === this.Numbering.Item.Type && this.Lines[CurLine].Info & paralineinfo_BreakPage)
        {
            this.Numbering.Item  = null;
            this.Numbering.Run   = null;
            this.Numbering.Line  = -1;
            this.Numbering.Range = -1;
        }

        this.Pages[CurPage].Set_EndLine( CurLine );
        PRS.RecalcResult = recalcresult_NextElement;
    }

    return true;
};

Paragraph.prototype.private_RecalculateLineAlign       = function(CurLine, CurPage, PRS, ParaPr, Fast)
{
    // Here we recalculate the width of spaces (and in special cases the additional
    // distance between characters) taking the paragraph alignment into account.
    // 1. If align = left, then inside each text gap we align it
    //    to the left border of the gap.
    // 2. If align = right, then inside each text gap we align it
    //    to the right border of the gap.
    // 3. If align = center, then inside each text gap we align it
    //    to the center of the gap.
    // 4. If align = justify, then
    //    4.1 If there is exactly 1 word inside the gap.
    //        4.1.1 If the gap in the line is 1 and the word takes up almost the whole line,
    //              we add to each letter in the word an additional distance between
    //              characters, so that the width of the word matches the width of the line.
    //        4.1.2 If the gap is the first, then we put the word to the left border of
    //              the gap
    //        4.1.3 If the gap is the last, then we put the word to the right
    //              border of the gap
    //        4.1.4 If the gap is neither the first nor the last, then we put the word in
    //              the middle of the gap
    //    4.2 If there are more than 1 words, then, based on the number of spaces between words in
    //        the gap, we increase them by as much as needed so that the right border of the last
    //        word matches the right border of the gap
    var PRSW = PRS;
    var PRSC = PRS.getCounterState();
    var PRSA = PRS.getAlignState();
    PRSA.Paragraph    = this;
    PRSA.LastW        = 0;
    PRSA.RecalcFast   = Fast;
    PRSA.RecalcResult = recalcresult_NextElement;
    PRSA.PageY        = this.Pages[CurPage].Bounds.Top;
    PRSA.PageX        = this.Pages[CurPage].Bounds.Left;

    var Line        = this.Lines[CurLine];
    var RangesCount = Line.Ranges.length;

    var isDoNotExpandShiftReturn = this.LogicDocument ? this.LogicDocument.IsDoNotExpandShiftReturn() : false;

    for (var CurRange = 0; CurRange < RangesCount; CurRange++)
    {
        var Range = Line.Ranges[CurRange];

        var StartPos = Range.StartPos;
        var EndPos   = Range.EndPos;

        PRSC.Reset( this, Range );

		PRSC.Range.W      = 0;
		PRSC.Range.WEnd   = 0;
		PRSC.Range.WBreak = 0;
        if ( true === this.Numbering.checkRange(CurRange, CurLine) )
            PRSC.Range.W += this.Numbering.WidthVisible;

        for ( var Pos = StartPos; Pos <= EndPos; Pos++ )
        {
            var Item = this.Content[Pos];
            Item.Recalculate_Range_Width( PRSC, CurLine, CurRange );
        }
		

        var JustifyWord  = 0;
        var JustifySpace = 0;
        var RangeWidth   = Range.XEnd - Range.X;

        var X = 0;
		
		let rtlShift = PRSC.SpaceLen;
		let bRtlAlign = ParaPr.Bidi;
		let jc = ParaPr.Jc;
	
		if (!this.bFromDocument && !PRS.isDocumentEditor() && bRtlAlign)
		{
			if (jc === AscCommon.align_Left)
				jc = AscCommon.align_Right;
			else if (jc === AscCommon.align_Right)
				jc = AscCommon.align_Left;
		}

        // If this segment contains only a formula, then the alignment of this segment is determined by the formula
        var ParaMath = this.Check_Range_OnlyMath(CurRange, CurLine);
        if (null !== ParaMath)
        {
            var Math_X      = ( 1 === RangesCount ? this.Pages[CurPage].X      + ParaPr.Ind.Left  : Range.X );
            var Math_XLimit = ( 1 === RangesCount ? this.Pages[CurPage].XLimit - ParaPr.Ind.Right : Range.XEnd );

            X = ParaMath.Get_AlignToLine(CurLine, CurRange, PRS.Page, Math_X, Math_XLimit);
        }
        else
        {
			if (this.Lines[CurLine].Info & paralineinfo_BadLeftTab)
			{
				if (bRtlAlign)
					X = Range.X + RangeWidth - Range.W - rtlShift;
				else
					X = Range.X;
				
				JustifyWord  = 0;
				JustifySpace = 0;
			}
			else
			{
				// RangeWidth - the width of the whole space in this segment, and Range.W - the width of the occupied space
				switch (jc)
				{
					case AscCommon.align_Left :
					{
						if (bRtlAlign)
						{
							X = Range.X + RangeWidth - Range.W - rtlShift;
							if (this.IsUseXLimit())
								X = Math.max(X, Range.X - rtlShift);
						}
						else
						{
							X = Range.X;
						}
						break;
					}
					case AscCommon.align_Right:
					{
						if (bRtlAlign)
						{
							X = Range.X - rtlShift;
							if (this.IsUseXLimit())
								X = Math.max(X, Range.X - rtlShift);
						}
						else
						{
							X = Range.X + RangeWidth - Range.W;
							if (this.IsUseXLimit())
								X = Math.max(X, Range.X);
						}
						
						break;
					}
					case AscCommon.align_Center:
					{
						if (bRtlAlign)
						{
							X = Range.X + (RangeWidth - Range.W) / 2 - rtlShift;
							if (this.IsUseXLimit())
								X = Math.max(X, Range.X - rtlShift);
						}
						else
						{
							X = Range.X + (RangeWidth - Range.W) / 2;
							if (this.IsUseXLimit())
								X = Math.max(X, Range.X);
						}
						break;
					}
					case AscCommon.align_Justify:
					{
						if (PRSC.ParaEnd || (PRSC.LineBreak && isDoNotExpandShiftReturn))
						{
							if (bRtlAlign)
								X = Range.X + RangeWidth - Range.W - rtlShift;
							else
								X = Range.X;
							
							JustifyWord  = 0;
							JustifySpace = 0;
						}
                        else if (1 === PRSC.Words || PRSC.Spaces <= 0)
                        {
							// We check by the number of spaces, since, for example, in Chinese there are no spaces, but
							// each hieroglyph goes as a separate word.
                            if (1 === RangesCount && !(Line.Info & paralineinfo_End) && !bRtlAlign)
                            {
								X = Range.X;
                                // Either the word takes up the line entirely, or not entirely, but the difference is very small
								// or it is a set of Chinese hieroglyphs (PRSC.Words > 1)
                                if ((RangeWidth - Range.W <= 0.05 * RangeWidth || PRSC.Words > 1) && PRSC.Letters > 1)
                                    JustifyWord = (RangeWidth - Range.W) / (PRSC.Letters - 1);
                            }
                            else if (0 === CurRange || Line.Info & paralineinfo_End)
                            {
                                // TODO: The check needs to be improved here, since center alignment is disabled for the whole
                                //       last line, but it needs to be disabled for the last segment in which the
                                //       end of the paragraph is.
								if (bRtlAlign)
									X = Range.X + RangeWidth - Range.W - rtlShift;
								else
									X = Range.X;
							}
							else if (CurRange === RangesCount - 1)
							{
								if (bRtlAlign)
									X = Range.X - rtlShift;
								else
									X = Range.X + RangeWidth - Range.W;
							}
							else
							{
								if (bRtlAlign)
									X = Range.X + (RangeWidth - Range.W) / 2 - rtlShift;
								else
									X = Range.X + (RangeWidth - Range.W) / 2;
							}
						}
						else
						{
							// TODO: Redo the check of the last segment in the last line (a flag needs to be set when PRS.End came in the segment)
							
							// The last gap of the last line need not be stretched to the full width.
							if (PRSC.Spaces > 0 && (!(Line.Info & paralineinfo_End) || CurRange !== Line.Ranges.length - 1))
							{
								if (bRtlAlign)
									X = Range.X - rtlShift;
								else
									X = Range.X;
								
								JustifySpace = (RangeWidth - Range.W) / PRSC.Spaces;
							}
							else
							{
								if (bRtlAlign)
									X = Range.X + RangeWidth - Range.W - rtlShift;
								else
									X = Range.X;
								
								JustifySpace = 0;
							}
						}
						break;
					}
					default:
					{
						if (bRtlAlign)
							X = Range.X + RangeWidth - Range.W - rtlShift;
						else
							X = Range.X;
						break;
					}
				}
			}
		}
		
        Range.Spaces = PRSC.Spaces + PRSC.SpacesSkip;

		PRSA.Range = Range;
		PRSA.LeftSpace = X - Range.X;
		PRSA.RTL = bRtlAlign;
		
        PRSA.X    = X;
        PRSA.Y    = this.Pages[CurPage].Y + this.Lines[CurLine].Y;
        PRSA.XEnd = Range.XEnd;
        PRSA.JustifyWord   = JustifyWord;
        PRSA.JustifySpace  = JustifySpace;
        PRSA.SpacesCounter = PRSC.Spaces;
        PRSA.SpacesSkip    = PRSC.SpacesSkip;
        PRSA.LettersSkip   = PRSC.LettersSkip;
        PRSA.RecalcResult  = recalcresult_NextElement;

        var _LineMetrics = this.Lines[CurLine].Metrics;
        PRSA.Y0 = (this.Pages[CurPage].Y + this.Lines[CurLine].Y - _LineMetrics.Ascent);
        PRSA.Y1 = (this.Pages[CurPage].Y + this.Lines[CurLine].Y + _LineMetrics.Descent);
        if (_LineMetrics.LineGap < 0)
            PRSA.Y1 += _LineMetrics.LineGap;

        this.Lines[CurLine].Ranges[CurRange].XVisible = X;

        if ( 0 === CurRange )
            this.Lines[CurLine].X = X - PRSW.XStart;

        if ( true === this.Numbering.checkRange(CurRange, CurLine) )
            PRSA.X += this.Numbering.WidthVisible;

        for ( var Pos = StartPos; Pos <= EndPos; Pos++ )
        {
            var Item = this.Content[Pos];
            Item.Recalculate_Range_Spaces(PRSA, CurLine, CurRange, CurPage);

            if (!(PRSA.RecalcResult & recalcresult_NextElement))
            {
                PRSW.RecalcResult = PRSA.RecalcResult;
                return PRSA.RecalcResult;
            }
        }
		
		Range.XEndVisible = PRSA.X;
		
		if (bRtlAlign)
		{
			Range.XVisible -= Range.WBreak + Range.WEnd;
			Range.XEndVisible -= Range.WBreak + Range.WEnd;
		}
    }

    return PRSA.RecalcResult;
};

Paragraph.prototype.private_RecalculateLineCheckFootnotes = function(CurLine, CurPage, PRS, ParaPr)
{
    if (!((PRS.RecalcResult & recalcresult_NextElement) || (PRS.RecalcResult & recalcresult_NextLine)))
        return false;

	if (PRS.Fast)
		return true;

	var oTopDocument  = PRS.TopDocument;
	var arrFootnotes  = [];
	var oLineBreakPos = this.GetLineEndPos(CurLine);
	for (var nIndex = 0, nCount = PRS.Footnotes.length; nIndex < nCount; ++nIndex)
	{
		var oFootnote = PRS.Footnotes[nIndex].FootnoteReference.GetFootnote();
		var oPos      = PRS.Footnotes[nIndex].Pos;

		// Check the position
		if (oLineBreakPos.Compare(oPos) <= 0)
			continue;

		arrFootnotes.push(oFootnote);
	}

	if (oTopDocument instanceof CDocument)
	{
		if (!oTopDocument.Footnotes.RecalculateFootnotes(PRS.PageAbs, PRS.ColumnAbs, this.Pages[CurPage].Y + this.Lines[CurLine].Bottom, arrFootnotes))
		{
			this.private_RecalculateMoveLineToNextPage(CurLine, CurPage, PRS, ParaPr);
			return false;
		}
	}

	return true;
};

Paragraph.prototype.private_RecalculateLineCheckEndnotes = function(CurLine, CurPage, PRS, ParaPr)
{
    if (!((PRS.RecalcResult & recalcresult_NextElement) || (PRS.RecalcResult & recalcresult_NextLine)) || PRS.Fast)
        return;

    var oTopDocument  = PRS.TopDocument;
    var arrEndnotes   = [];
    var oLineBreakPos = this.GetLineEndPos(CurLine);
    for (var nIndex = 0, nCount = PRS.Endnotes.length; nIndex < nCount; ++nIndex)
    {
        var oEndnote = PRS.Endnotes[nIndex].EndnoteReference.GetFootnote();
        var oPos     = PRS.Endnotes[nIndex].Pos;

        // Check the position
        if (oLineBreakPos.Compare(oPos) <= 0)
            continue;

        arrEndnotes.push(oEndnote);
    }

    if (oTopDocument instanceof CDocument)
        oTopDocument.GetEndnotesController().RegisterEndnotes(PRS.PageAbs, arrEndnotes);
};

Paragraph.prototype.private_RecalculateRange           = function(CurRange, CurLine, CurPage, RangesCount, PRS, paraPr)
{
    // Find the starting position of this segment
    var StartPos = 0;
    if ( 0 === CurLine && 0 === CurRange )
        StartPos = 0;
    else if ( CurRange > 0 )
        StartPos = this.Lines[CurLine].Ranges[CurRange - 1].EndPos;
    else
        StartPos = this.Lines[CurLine - 1].Ranges[ this.Lines[CurLine - 1].Ranges.length - 1 ].EndPos;

    var Line = this.Lines[CurLine];
    var Range = Line.Ranges[CurRange];
	
	this.Lines[CurLine].setRangeStartPos(CurRange, StartPos);
	
	// Correct first line indentation if previous ranges were empty
	if (PRS.UseFirstLine && 0 !== CurRange && PRS.EmptyLine)
	{
		let shift = 0;
		if (PRS.getCompatibilityMode() >= AscCommon.document_compatibility_mode_Word15)
			shift = Math.max(paraPr.Ind.FirstLine, 0);
		else
			shift = paraPr.Ind.FirstLine < -AscWord.EPSILON ? paraPr.Ind.Left + paraPr.Ind.FirstLine : paraPr.Ind.FirstLine;
			
		if (paraPr.Bidi)
			Range.XEnd -= shift;
		else
			Range.X += shift;
	}
	
	PRS.resetRange(Range);

    var ContentLen = this.Content.length;

    var Pos = StartPos;
    for ( ;Pos < ContentLen; Pos++ )
    {
        var Item = this.Content[Pos];

        if ( para_Math === Item.Type )
        {
            var NotInlineMath = this.CheckMathPara(Pos);
            if (true === NotInlineMath && true !== PRS.EmptyLine)
            {
                PRS.ForceNewLine = true;
                PRS.NewRange = true;
                Pos--;
                break;
            }
            // TODO: This check should be moved to the paragraph content change
            Item.Set_Inline(true !== NotInlineMath);
        }

        if ( ( 0 === Pos && 0 === CurLine && 0 === CurRange ) || Pos !== StartPos )
        {
            Item.Recalculate_Reset(CurRange, CurLine);
        }

        PRS.Update_CurPos( Pos, 0 );
        Item.Recalculate_Range( PRS, paraPr, 1 );

        if ( true === PRS.NewRange )
        {
            break;
        }
    }

    if ( Pos >= ContentLen )
        Pos = ContentLen - 1;

    if (PRS.RecalcResult & recalcresult_NextLine)
    {
        // Our segment was recalculated normally and here 2 variants are possible:
        // 1. The segment ended at this position
        // 2. Not everything fit into the given segment and the break must be placed at the PRS.LineBreakPos position

        if ( true === PRS.MoveToLBP )
        {
            // Mark that the segment ends at the given position
            this.private_RecalculateRangeEndPos( PRS, PRS.LineBreakPos, 0 );
        }
        else
			this.Lines[CurLine].setRangeEndPos(CurRange, Pos);
    }
};

Paragraph.prototype.private_RecalculateRangeEndPos     = function(PRS, PRP, Depth)
{
    var CurLine  = PRS.Line;
    var CurRange = PRS.Range;
    var CurPos   = PRP.Get(Depth);

    this.Content[CurPos].Recalculate_Set_RangeEndPos(PRS, PRP, Depth + 1);
	this.Lines[CurLine].setRangeEndPos(CurRange, CurPos);
};

Paragraph.prototype.private_RecalculateGetTabPos = function(PRS, X, ParaPr, CurPage, NumTab)
{
	let contentFrame = this.GetPageContentFrame(CurPage);
	
	let startX = contentFrame.X;
	let endX   = contentFrame.XLimit;
	
	let paraFrame = this.Get_FramePr();
	if (paraFrame)
	{
		startX = 0;
		endX   = paraFrame.W;
	}
	
	if (PRS.RangesCount > 0 && Math.abs(PRS.Ranges[0].X0 - contentFrame.X) < 0.001)
		startX = PRS.Ranges[0].X1;
	
	if (this.isRtlDirection())
	{
		let pageRel = this.GetRelativePage(CurPage);
		let pageLimits = this.Parent.Get_PageLimits(pageRel);
		
		let range = this.Lines[PRS.Line].Ranges[PRS.Range];
		X = X - range.X + pageLimits.XLimit - range.XEnd;
		startX = pageLimits.XLimit - endX;
	}
	
	// If this paragraph has tabs, then we search among them
	// Add the left border as a tab
	let tabs = [];
	let addLefInd = true;
	let paraTabs  = ParaPr.Tabs;
	for (let tabIndex = 0, tabCount = paraTabs.GetCount(); tabIndex < tabCount; ++tabIndex)
	{
		let tab    = paraTabs.Get(tabIndex);
		let tabPos = tab.Pos + startX;
		
		if (addLefInd && tabPos > startX + ParaPr.Ind.Left)
		{
			tabs.push(new CParaTab(tab_Left, ParaPr.Ind.Left));
			addLefInd = false;
		}
		
		if (tab_Clear !== tab.Value)
			tabs.push(tab);
	}
	
	if (addLefInd)
		tabs.push(new CParaTab(tab_Left, ParaPr.Ind.Left));
	
	let customTab = null;
	for (let tabIndex = 0, tabCount = tabs.length; tabIndex < tabCount; ++tabIndex)
	{
		let tab = tabs[tabIndex];
		
		// TODO: For now let us make an error margin correction here. When we make all our values be stored
		//       in the same units as in the Docx format, then here the ordinary comparison can be restored (see bug 22586)
		//       The difference with NumTab arose because of bug 22586, a non-strict comparison cannot be left everywhere because of bug 32051.
		
		let twX      = AscCommon.MMToTwips(X);
		let twTabPos = AscCommon.MMToTwips(tab.Pos + startX);
		
		if ((true === NumTab && twX <= twTabPos) || (true !== NumTab && twX < twTabPos))
		{
			customTab = tab;
			break;
		}
	}

    var isTabToRightEdge = false;

    var NewX = 0;

    // If there are no tabs, or their positions are to the left of the current position, we put the default tab
    var DefTab = ParaPr.DefaultTab != null ? ParaPr.DefaultTab : AscCommonWord.Default_Tab_Stop;
	if (customTab)
	{
		NewX = customTab.Pos + startX;
	}
    else
    {
        if ( X < startX + ParaPr.Ind.Left )
        {
            NewX = startX + ParaPr.Ind.Left;
        }
        else if (DefTab < 0.001)
        {
            NewX = X;
        }
        else
        {
            NewX = startX;
            while ( X >= NewX - 0.001 )
                NewX += DefTab;
        }

		// This is how Word works: if a tab started in an allowed segment, and ends outside of it,
		// then we limit it by the right margin of the document, but only if the right indent of the paragraph
		// is non-positive (<= 0). (see bug 32345)
        var twX      = AscCommon.MMToTwips(X);
        var twEndPos = AscCommon.MMToTwips(endX);
        var twNewX   = AscCommon.MMToTwips(NewX);

        if (twX < twEndPos && twNewX >= twEndPos && AscCommon.MMToTwips(ParaPr.Ind.Right) <= 0)
		{
			NewX = endX;
			isTabToRightEdge = true;
		}
    }

	return {
		TabWidth     : NewX - X,
		TabValue     : customTab ? customTab.Value : tab_Left,
		DefaultTab   : !customTab,
		TabLeader    : customTab ? customTab.Leader : Asc.c_oAscTabLeader.None,
		TabRightEdge : isTabToRightEdge,
		PageX        : startX,
		PageXLimit   : endX
	};
};

Paragraph.prototype.private_CheckSkipKeepLinesAndWidowControl = function(CurPage)
{
    var bSkipWidowAndKeepLines = false;
    if (this.ColumnsCount > 1)
    {
        var bWrapDrawing = false;
        for (var TempPage = 0; TempPage <= CurPage; ++TempPage)
        {
            for (var DrawingIndex = 0, DrawingsCount = this.Pages[TempPage].Drawings.length; DrawingIndex < DrawingsCount; ++DrawingIndex)
            {
                if (this.Pages[TempPage].Drawings[DrawingIndex].Use_TextWrap())
                {
                    bWrapDrawing = true;
                    break;
                }
            }

            if (bWrapDrawing)
                break;
        }

        bSkipWidowAndKeepLines = bWrapDrawing;
    }

    return bSkipWidowAndKeepLines;
};

Paragraph.prototype.private_CheckColumnBreak = function(CurPage)
{
    if (this.IsEmptyPage(CurPage))
        return;

    var Page = this.Pages[CurPage];
    var Line = this.Lines[Page.EndLine];

    if (!Line)
        return;

    if (Line.Info & paralineinfo_BreakPage && !(Line.Info & paralineinfo_BreakRealPage))
    {
        if (this.bFromDocument && this.LogicDocument)
            this.LogicDocument.OnColumnBreak_WhileRecalculate();
    }
};

Paragraph.prototype.private_RecalculateMoveLineToNextPage = function(CurLine, CurPage, PRS, ParaPr)
{
	// TODO: Non-breaking paragraphs and widow lines inside columns together with floating objects are not calculated yet
	var bSkipWidowAndKeepLines = this.private_CheckSkipKeepLinesAndWidowControl(CurPage);

	// Check the widow line
	if (this.Parent instanceof CDocument
		&& false === bSkipWidowAndKeepLines
		&& true === this.Parent.RecalcInfo.Can_RecalcWidowControl()
		&& true === ParaPr.WidowControl
		&& CurLine - this.Pages[CurPage].StartLine <= 1
		&& CurLine >= 1 && true != PRS.BreakPageLine
		&& ( 0 === CurPage && null != this.Get_DocumentPrev() ) )
	{
		// We call this function to delete pictures from the previous page
		this.Recalculate_Drawing_AddPageBreak(0, 0, true);

		// TODO: Here the break must be done right away if there were no wrapping objects in the line
		this.Parent.RecalcInfo.Set_WidowControl(this, CurLine - 1);
		PRS.RecalcResult = recalcresult_CurPage | recalcresultflags_Column;
		return false;
	}
	else
	{
		// We take non-breaking paragraphs into account:
		//   1. In Word2010 (version <= 14) we simply check, if the paragraph is split into 2 pages, then
		//      we move it to a new page. Also we do not take non-breaking paragraphs inside tables into account.
		//   2. In Word2016 (version >= 15), in addition to the previous, we are guided by columns: we try to place the current
		//      page of the paragraph in some column (recalculating them in turn), if the paragraph
		//      is still not calculated to the end, then we place it in the first column and do a break to the next
		//      page.
		if (true === ParaPr.KeepLines && false === bSkipWidowAndKeepLines)
		{
			let compatibilityMode = PRS.getCompatibilityMode();
			if (compatibilityMode <= AscCommon.document_compatibility_mode_Word14)
			{
				if (null != this.Get_DocumentPrev() && !this.IsTableCellContent() && 0 === CurPage)
				{
					CurLine = 0;
					PRS.RunRecalcInfoBreak = null;
				}
			}
			else if (compatibilityMode >= AscCommon.document_compatibility_mode_Word15)
			{
				// TODO: Sort out Word 2016
				if (null != this.Get_DocumentPrev() && 0 === CurPage)
				{
					CurLine = 0;
					PRS.RunRecalcInfoBreak = null;
				}
			}
		}

		// Restore the position of the bottom border of the previous page
		this.Pages[CurPage].Bounds.Bottom = PRS.LinePrevBottom;
		this.Pages[CurPage].Set_EndLine( CurLine - 1 );

		if ( 0 === CurLine )
			this.Lines[-1] = new CParaLine(0);

		// Add a page break
		PRS.RecalcResult = recalcresult_NextPage;
		return false;
	}
};

Paragraph.prototype.private_CheckNeedBeforeSpacing = function(CurPage, Parent, PageAbs, ParaPr)
{
	if (CurPage <= 0)
	{
		let oPrevElement = this.GetPrevDocumentElement();
		while (oPrevElement && !oPrevElement.IsInline())
		{
			oPrevElement = oPrevElement.GetPrevDocumentElement();
		}

		return (!oPrevElement
			|| oPrevElement.GetAbsolutePage(oPrevElement.GetPagesCount() - 1) >= PageAbs
			|| !oPrevElement.IsParagraph()
			|| oPrevElement.Get_SectionPr());
	}

	if (!this.Check_FirstPage(CurPage))
	{
		// If on the previous pages there were only page and column breaks, then we add the distance
		if (this.Check_FirstPage(CurPage, true))
			return true;
		else
			return false;
	}

	if (this.LogicDocument
		&& this.LogicDocument.GetCompatibilityMode
		&& this.LogicDocument.GetCompatibilityMode() <= AscCommon.document_compatibility_mode_Word14
		&& true === ParaPr.PageBreakBefore)
		return true;
	
	let topDocument = this.GetTopDocumentContent();
	if (!(topDocument instanceof AscWord.Document) || this.IsTableCellContent())
	{
		if (Parent instanceof AscFormat.CDrawingDocContent && 0 !== CurPage)
			return false;
		
		return true;
	}

	// If we got here, it means we are either at the top level, or in a block control that lies at the top level.
	// Further everything depends on which page we are on. If on the first page of this section,
	// then we add the distance, and if not - no. But the counting of the first page here does not match how it is
	// counted for numbering. If the section break is on the current page, then this very page is considered the first one.

	let documentSections = topDocument.GetSections();
	let sectionIndex     = documentSections.GetIndexByElement(this);
	let firstParagraph   = -1 !== sectionIndex ? documentSections.GetFirstParagraph(sectionIndex) : null;
	
	return (0 !== sectionIndex && (!firstParagraph || firstParagraph.GetAbsolutePage(0) === PageAbs));
};

Paragraph.prototype.ShapeText = function()
{
	if (!this.RecalcInfo.ShapeText)
		return;

	// TODO: Code for testing the speed of the ShapeText function
	// let nRecalcId = this.LogicDocument ? this.LogicDocument.GetRecalcId() : -1;
	// if (this.ShapeId === nRecalcId)
	// 	return;
	//
	// this.ShapeId = nRecalcId;

	// TODO: Currently we shape the text in the whole paragraph entirely. To speed up, we need to track the positions where
	//       changes occurred (then to the left and right find the positions of a space/tab or another word separator)
	//       and shape the text only in the given interval

	AscWord.ParagraphTextShaper.Shape(this);
	this.RecalcInfo.ShapeText = false;
};
Paragraph.prototype.HyphenateText = function()
{
	if (!this.RecalcInfo.HyphenateText || !this.isAutoHyphenation())
		return;
	
	AscWord.TextHyphenator.hyphenate(this);
};

Paragraph.prototype.ShapeTextInRange = function(oStartPos, oEndPos)
{
	AscWord.ParagraphTextShaper.ShapeRange(this, oStartPos, oEndPos, true);
};
Paragraph.prototype.GetLigatureEndPos = function(oStartPos)
{
	let oLigature = this.GetNextRunElement(oStartPos);
	if (!oLigature || !oLigature.IsText())
		return oStartPos;

	if (!oLigature.IsLigature())
	{
		let oResultPos = oStartPos.Copy();
		oResultPos.Update(oStartPos.GetPos(oStartPos.GetDepth()) + 1, oStartPos.GetDepth());
		return oStartPos;
	}

	let oCurrentPos = oStartPos;
	let oSearchPos = new CParagraphSearchPos();
	this.Get_RightPos(oSearchPos, oCurrentPos, false);

	while (oSearchPos.IsFound())
	{
		oCurrentPos = oSearchPos.GetPos().Copy();

		let oNext = this.GetNextRunElement(oCurrentPos);
		let oPrev = this.GetPrevRunElement(oCurrentPos);

		if (!oPrev
			|| !oNext
			|| !oPrev.IsText()
			|| !oNext.IsText()
			|| !oNext.IsLigatureContinue())
			break;

		oSearchPos.Reset();
		this.Get_RightPos(oSearchPos, oCurrentPos, false);

		if (!oSearchPos.IsFound())
			break;
	}

	return oCurrentPos;
};
Paragraph.prototype.CollectRunItemsInRange = function(oStartPos, oEndPos)
{
	let arrPositions = [];
	let arrItems     = [];

	this.CheckRunContent(function(oRun, nStartPos, nEndPos, oCurrentPos)
	{
		for (let nPos = nStartPos; nPos < nEndPos; ++nPos)
		{
			let oParaPos = oCurrentPos.Copy();
			oParaPos.Add(nPos);

			arrItems.push(oRun.GetElement(nPos));
			arrPositions.push(oParaPos);
		}
	}, oStartPos, oEndPos, true);

	return {
		Positions : arrPositions,
		Items     : arrItems
	};
};
Paragraph.prototype.FindLineBreakInLongWord = function(nWidth, oLineStartPos, oCurPos)
{
	// TODO: When the types HB_GLYPH_FLAG_UNSAFE_TO_BREAK, HB_GLYPH_FLAG_UNSAFE_TO_CONCAT are passed through,
	//       rework the search for the starting point for forming the text here

	let oInfo = this.CollectRunItemsInRange(oLineStartPos, oCurPos);

	let arrPositions = oInfo.Positions;
	let arrItems     = oInfo.Items;

	// Logically the first position MUST match oLineStartPos, therefore
	// we do not give a break at the first position, so that at least 1 character is on the line
	if (arrPositions.length <= 1)
		return oCurPos;

	let oBreakPosition = oCurPos;
	let nLastPos       = arrPositions.length - 1;
	while (nLastPos > 0)
	{
		// TODO: Maybe the check here should be changed (or supplemented) to a check of whether a character can be
		//       at the start of a line and whether the previous one can be at the end of a line
		while (arrItems[nLastPos].IsCombiningMark() && nLastPos > 0)
		{
			nLastPos--;
		}

		if (0 === nLastPos)
			return oBreakPosition;

		oBreakPosition = arrPositions[nLastPos];

		this.ShapeTextInRange(oLineStartPos, arrPositions[nLastPos]);

		let nTempWidth = 0;
		for (let nPos = 0; nPos < nLastPos; ++nPos)
		{
			nTempWidth += arrItems[nPos].GetWidth();
		}

		if (nTempWidth < nWidth)
			return arrPositions[nLastPos];

		nLastPos--;
	}

	this.ShapeTextInRange(oLineStartPos, arrPositions[1]);
	return arrPositions[1];
};
Paragraph.prototype.Recalculate_SetRangeBounds = function(CurLine, CurRange, oStartPos, oEndPos)
{
	let nStartPos = oStartPos.Get(0);
	let nEndPos   = oEndPos.Get(0);

	for (let nPos = nStartPos; nPos <= nEndPos; ++nPos)
	{
		let oItem = this.Content[nPos];
		if (nPos !== nStartPos)
			oItem.Recalculate_Reset(CurRange, CurLine);

		oItem.Recalculate_SetRangeBounds(CurLine, CurRange, nPos === nStartPos ? oStartPos : null, nPos === nEndPos ? oEndPos : null, 1);
	}
};
Paragraph.prototype.GetContentWidthInRange = function(oStartPos, oEndPos)
{
	let nWidth = 0;

	let nStartPos = oStartPos && 0 <= oStartPos.GetDepth()? oStartPos.Get(0) : 0;
	let nEndPos   = oEndPos && 0 <= oEndPos.GetDepth() ? oEndPos.Get(0) : this.Content.length - 1;

	for (let nPos = nStartPos; nPos <= nEndPos; ++nPos)
	{
		nWidth += this.Content[nPos].GetContentWidthInRange(nPos === nStartPos ? oStartPos : null, nPos === nEndPos ? oEndPos : null, 1);
	}

	return nWidth;
};


var ERecalcPageType =
{
    START   : 0x00, // start the recalculation again, from the start of the page
    ELEMENT : 0x01, // start the recalculation again, starting from the given element
    Y       : 0x02  // start the recalculation again, starting from the given vertical position
};

function CRecalcPageType()
{
    this.Type    = ERecalcPageType.START;
    this.Element = null;
    this.Y       = -1;
}

CRecalcPageType.prototype.Reset = function()
{
    this.Type    = ERecalcPageType.START;
    this.Element = null;
    this.Y       = -1;
};
CRecalcPageType.prototype.Set_Element = function(Element)
{
    this.Type    = ERecalcPageType.Element;
    this.Element = Element;
};
CRecalcPageType.prototype.Set_Y = function(Y)
{
    this.Type = ERecalcPageType.Y;
    this.Y    = Y;
};

var paralineinfo_BreakPage     = 0x0001; // There is a PageBreak or ColumnBreak in the line
var paralineinfo_Empty         = 0x0002; // The line is empty
var paralineinfo_End           = 0x0004; // The last line of the paragraph
var paralineinfo_RangeY        = 0x0008; // The line starts after some wrapping object
var paralineinfo_BreakRealPage = 0x0010; // There is a PageBreak in the line
var paralineinfo_BadLeftTab    = 0x0020; // There is a left tab in the line that is to the right of the right border
var paralineinfo_Notes         = 0x0040; // There are footnotes in the line
var paralineinfo_TextOnLine    = 0x0080; // Whether there is text in the line
var paralineinfo_BreakLine     = 0x0100; // The line ended with a line break
var paralineinfo_LongWord      = 0x0200; // There is a long word in the line that did not fit
let paralineinfo_AutoHyphen    = 0x0400; // The line ended with an automatic hyphenation

function CParaLine()
{
    this.Y       = 0; // BaseLine position
    this.Top     = 0;
    this.Bottom  = 0;
    this.Metrics = new CParaLineMetrics();
    this.Ranges  = []; // Array of CParaLineRanges
    this.Info    = 0;  // Bitwise information about the line:
                       // 1 bit : whether there is a PageBreak in the line
                       // 2 bit : whether the line is empty (not counting PageBreak)
                       // 3 bit : whether this is the last line (i.e. the line with ParaEnd)
                       // 4 bit : the line is moved along Y because of a wrapping object
	this.CF      = [];
}
CParaLine.prototype =
{
    Shift : function(Dx, Dy)
    {
        // We do not move anything along Y, since all the Y values of a line are relative to the start of the page of this paragraph
        for (var CurRange = 0, RangesCount = this.Ranges.length; CurRange < RangesCount; CurRange++)
        {
            this.Ranges[CurRange].Shift(Dx, Dy);
        }
    },

    Get_StartPos : function()
    {
        if (this.Ranges.length <= 0)
            return 0;

        return this.Ranges[0].StartPos;
    },

    Get_EndPos : function()
    {
        if (this.Ranges.length <= 0)
            return 0;

        return this.Ranges[this.Ranges.length - 1].EndPos;
    },

    Copy : function()
    {
        var NewLine = new CParaLine();

        NewLine.Y      = this.Y;
        NewLine.Top    = this.Top;
        NewLine.Bottom = this.Bottom;

        NewLine.Metrics.Ascent      = this.Ascent;
        NewLine.Metrics.Descent     = this.Descent;
        NewLine.Metrics.TextAscent  = this.TextAscent;
        NewLine.Metrics.TextAscent2 = this.TextAscent2;
        NewLine.Metrics.TextDescent = this.TextDescent;
        NewLine.Metrics.LineGap     = this.LineGap;

        for (var CurRange = 0, RangesCount = this.Ranges.length; CurRange < RangesCount; CurRange++)
        {
            NewLine.Ranges[CurRange] = this.Ranges[CurRange].Copy();
        }

        NewLine.Info = this.Info;

        return NewLine;
    },

    Reset : function()
    {
        //this.Y        = 0;
        this.Top      = 0;
        this.Bottom   = 0;
        this.Metrics  = new CParaLineMetrics();
        this.Ranges   = [];
        this.Info     = 0;
    }
};
CParaLine.prototype.addRange = function(x, xEnd)
{
	this.Ranges.push(new AscWord.CParaLineRange(x, xEnd));
};
CParaLine.prototype.setRangeStartPos = function(rangeIndex, startPos)
{
	this.Ranges[rangeIndex].StartPos = startPos;
};
CParaLine.prototype.setRangeEndPos = function(rangeIndex, endPos)
{
	this.Ranges[rangeIndex].EndPos = endPos;
};

function CParaLineMetrics()
{
    this.Ascent      = 0; // Height above the BaseLine
    this.Descent     = 0; // Height after the BaseLine
    this.TextAscent  = 0; // Height of the text above the BaseLine
    this.TextAscent2 = 0; // Height of the text above the BaseLine
    this.TextDescent = 0; // Height of the text after the BaseLine
    this.LineGap     = 0; // Additional distance between lines
}

CParaLineMetrics.prototype =
{
    Update : function(TextAscent, TextAscent2, TextDescent, Ascent, Descent, ParaPr)
    {
        if ( TextAscent > this.TextAscent )
            this.TextAscent = TextAscent;

        if ( TextAscent2 > this.TextAscent2 )
            this.TextAscent2 = TextAscent2;

        if ( TextDescent > this.TextDescent )
            this.TextDescent = TextDescent;

        if ( Ascent > this.Ascent )
            this.Ascent = Ascent;

        if ( Descent > this.Descent )
            this.Descent = Descent;

        if ( this.Ascent < this.TextAscent )
            this.Ascent = this.TextAscent;

        if ( this.Descent < this.TextDescent )
            this.Descent = this.TextDescent;

        this.LineGap = this.Recalculate_LineGap( ParaPr, this.TextAscent, this.TextDescent );

        if (Asc.linerule_AtLeast === ParaPr.Spacing.LineRule && (this.Ascent + this.Descent + this.LineGap) > (this.TextAscent + this.TextDescent))
        {
            // In such a situation Word places the text at the bottom of the line
            this.Ascent  = this.Ascent + this.LineGap;
            this.LineGap = 0;
        }
    },

    Recalculate_LineGap : function(ParaPr, TextAscent, TextDescent)
    {
        var LineGap = 0;
        switch ( ParaPr.Spacing.LineRule )
        {
            case Asc.linerule_Auto:
            {
                // normAutofit line spacing reduction is applied here, so it stays out of the calculated
                // paragraph properties that the interface shows and Format Painter copies
                var Line = ParaPr.Spacing.Line;
                if ( undefined !== ParaPr.LnSpcReduction && null !== ParaPr.LnSpcReduction )
                    Line -= ParaPr.LnSpcReduction;

                LineGap = ( TextAscent + TextDescent ) * ( Line - 1 );
                break;
            }
            case Asc.linerule_Exact:
            {
                var ExactValue = Math.max( 25.4 / 72, ParaPr.Spacing.Line );
                LineGap = ExactValue - ( TextAscent + TextDescent );

                var Gap = this.Ascent + this.Descent - ExactValue;

                if ( Gap > 0 )
                {
                    var DescentDiff = this.Descent - this.TextDescent;

                    if ( DescentDiff > 0 )
                    {
                        if ( DescentDiff < Gap )
                        {
                            this.Descent = this.TextDescent;
                            Gap -= DescentDiff;
                        }
                        else
                        {
                            this.Descent -= Gap;
                            Gap = 0;
                        }
                    }

                    var AscentDiff = this.Ascent - this.TextAscent;

                    if ( AscentDiff > 0 )
                    {
                        if ( AscentDiff < Gap )
                        {
                            this.Ascent = this.TextAscent;
                            Gap -= AscentDiff;
                        }
                        else
                        {
                            this.Ascent -= Gap;
                            Gap = 0;
                        }
                    }

                    if ( Gap > 0 )
                    {
                        // Decrease TextAscent and TextDescent proportionally
                        var OldTA = this.TextAscent;
                        var OldTD = this.TextDescent;

                        var Sum = OldTA + OldTD;

                        this.Ascent  = OldTA * (Sum - Gap) / Sum;
                        this.Descent = OldTD * (Sum - Gap) / Sum;
                    }
                }
                else
                {
                    this.Ascent -= Gap; // everything into Ascent
                }

                LineGap = 0;


                break;
            }
            case Asc.linerule_AtLeast:
            {
                var TargetLineGap = ParaPr.Spacing.Line;
                var TextLineGap   = TextAscent + TextDescent;
                var RealLineGap   = this.Ascent + this.Descent;

                // A special case when there is no text at all in the line
                if (Math.abs(TextLineGap) < 0.001 || RealLineGap >= TargetLineGap)
                    LineGap = 0;
                else
                    LineGap = TargetLineGap - RealLineGap;

                break;
            }

        }
        return LineGap;
    }
};
CParaLineMetrics.prototype.Copy = function()
{
	var oMetrics = new CParaLineMetrics();

	oMetrics.Ascent      = this.Ascent;
	oMetrics.Descent     = this.Descent;
	oMetrics.TextAscent  = this.TextAscent;
	oMetrics.TextAscent2 = this.TextAscent2;
	oMetrics.TextDescent = this.TextDescent;
	oMetrics.LineGap     = this.LineGap;

	return oMetrics;
};
CParaLineMetrics.prototype.IsEqual = function(oMetrics)
{
	return (Math.abs(oMetrics.Ascent - this.Ascent) < 0.001
		&& Math.abs(oMetrics.Descent - this.Descent) < 0.001
		&& Math.abs(oMetrics.TextAscent - this.TextAscent) < 0.001
		&& Math.abs(oMetrics.TextAscent2 - this.TextAscent2) < 0.001
		&& Math.abs(oMetrics.TextDescent - this.TextDescent) < 0.001
		&& Math.abs(oMetrics.LineGap - this.LineGap) < 0.001);
};
CParaLineMetrics.prototype.Reset = function()
{
	this.Ascent      = 0;
	this.Descent     = 0;
	this.TextAscent  = 0;
	this.TextAscent2 = 0;
	this.TextDescent = 0;
	this.LineGap     = 0;
};

function CParaLineRange(X, XEnd)
{
	this.X           = X;    // The starting position of the segment without taking the content alignment into account
	this.XVisible    = 0;    // The starting position of the segment taking the content alignment into account
	this.XEnd        = XEnd; // The limit value along X for this segment
	this.XEndVisible = X;    // Where the content in this segment actually ends
	this.StartPos    = 0;    // The position in the paragraph content from which this segment starts
	this.EndPos      = 0;    // The position in the paragraph content at which this segment ends
	this.W           = 0;
	this.Spaces      = 0;    // The number of spaces in the segment, not counting spaces at the end of the segment
	this.WEnd        = 0;    // If there is a paragraph end mark in this segment, then this is its width
	this.WBreak      = 0;    // If there is a line/column/page break at the end of the segment
}

CParaLineRange.prototype =
{
    Shift : function(Dx, Dy)
    {
		this.X           += Dx;
		this.XEnd        += Dx;
		this.XVisible    += Dx;
		this.XEndVisible += Dx;
		
		if (this.XEndOrigin)
			this.XEndOrigin += Dx;
    },

    Copy : function()
    {
        var NewRange = new CParaLineRange();

        NewRange.X           = this.X;
        NewRange.XVisible    = this.XVisible;
        NewRange.XEnd        = this.XEnd;
		NewRange.XEndVisible = this.XEndVisible;
        NewRange.StartPos    = this.StartPos;
        NewRange.EndPos      = this.EndPos;
        NewRange.W           = this.W;
        NewRange.Spaces      = this.Spaces;
		
		if (this.XEndOrigin)
			NewRange.XEndOrigin = this.XEndOrigin;

        return NewRange;
    }
};
CParaLineRange.prototype.CorrectX = function(nX)
{
	let x = nX;

	if (x > this.XEnd)
		x = this.XEnd;

	if (x < this.X)
		x = this.X;

	return x;
};
CParaLineRange.prototype.IsZeroRange = function()
{
	return ((this.XEnd - this.X) < 0.001);
};
CParaLineRange.prototype.getXEndOrigin = function()
{
	return (undefined !== this.XEndOrigin ? this.XEndOrigin : this.XEnd);
};
AscWord.CParaLineRange = CParaLineRange;

function CParaPage(X, Y, XLimit, YLimit, FirstLine)
{
    this.X         = X;
    this.Y         = Y;
    this.XLimit    = XLimit;
    this.YLimit    = YLimit;
    this.FirstLine = FirstLine;
    this.Bounds    = new CDocumentBounds( X, Y, XLimit, Y );
    this.StartLine = FirstLine; // The number of the line with which this page starts
    this.EndLine   = FirstLine; // The number of the last line on this page
    this.TextPr    = null;      // Calculated text settings for the start of the page

    this.Drawings  = [];
    this.EndInfo   = new CParagraphPageEndInfo();
}

CParaPage.prototype =
{
    Reset : function(X, Y, XLimit, YLimit, FirstLine)
    {
        this.X         = X;
        this.Y         = Y;
        this.XLimit    = XLimit;
        this.YLimit    = YLimit;
        this.FirstLine = FirstLine;
        this.Bounds    = new CDocumentBounds( X, Y, XLimit, Y );
        this.StartLine = FirstLine;
        this.Drawings  = [];
    },

    Shift : function(Dx, Dy)
    {
        this.X      += Dx;
        this.Y      += Dy;
        this.XLimit += Dx;
        this.YLimit += Dy;
        this.Bounds.Shift( Dx, Dy );
    },

    Set_EndLine : function(EndLine)
    {
        this.EndLine = EndLine;
    },

    Add_Drawing : function(Item)
    {
        this.Drawings.push(Item);
    },

    Copy : function()
    {
        var NewPage = new CParaPage();

        NewPage.X             = this.X;
        NewPage.Y             = this.Y;
        NewPage.XLimit        = this.XLimit;
        NewPage.YLimit        = this.YLimit;
        NewPage.FirstLine     = this.FirstLine;

        NewPage.Bounds.Left   = this.Bounds.Left;
        NewPage.Bounds.Right  = this.Bounds.Right;
        NewPage.Bounds.Top    = this.Bounds.Top;
        NewPage.Bounds.Bottom = this.Bounds.Bottom;

        NewPage.StartLine     = this.StartLine;
        NewPage.EndLine       = this.EndLine;

        var Count = this.Drawings.length;
        for ( var Index = 0; Index < Count; Index++ )
        {
            NewPage.Drawings.push( this.Drawings[Index] );
        }

        NewPage.EndInfo = this.EndInfo.Copy();

        return NewPage;
    }
};

function CParagraphRecalculateTabInfo()
{
    this.TabPos =  0;
    this.X      =  0;
    this.Value  = -1;
    this.Item   = null;
}

CParagraphRecalculateTabInfo.prototype =
{
    Reset : function()
    {
        this.TabPos =  0;
        this.X      =  0;
        this.Value  = -1;
        this.Item   = null;
    }
};

function ParagraphRecalculateStateBase()
{
	this.locked = false;
}
ParagraphRecalculateStateBase.prototype.isLocked = function()
{
	return this.locked;
};
ParagraphRecalculateStateBase.prototype.lock = function()
{
	this.locked = true;
};
ParagraphRecalculateStateBase.prototype.unlock = function()
{
	this.locked = false;
};
window['AscWord'].ParagraphRecalculateStateBase = ParagraphRecalculateStateBase;

function ParagraphStatePool()
{
	this.wrap    = [];
	this.endInfo = [];
	this.draw    = [];
}
ParagraphStatePool.prototype.getInstance = function(pool, className)
{
	let instance = null;
	for (let i = 0, n = pool.length; i < n; ++i)
	{
		if (!pool[i].isLocked())
		{
			instance = pool[i];
			break;
		}
	}
	
	if (!instance)
	{
		instance = new className();
		pool.push(instance);
	}
	
	instance.lock();
	return instance;
};
ParagraphStatePool.prototype.release = function(instance)
{
	instance.unlock();
};
ParagraphStatePool.prototype.getWrapState = function()
{
	return this.getInstance(this.wrap, CParagraphRecalculateStateWrap);
};
ParagraphStatePool.prototype.getEndInfoState = function()
{
	return this.getInstance(this.endInfo, CParagraphRecalculateStateInfo);
};
ParagraphStatePool.prototype.getDrawState = function()
{
	return this.getInstance(this.draw, AscWord.ParagraphDrawState);
};
window['AscWord'].ParagraphStatePool = new ParagraphStatePool();

function CParagraphRecalculateStateWrap()
{
	ParagraphRecalculateStateBase.call(this);
	
    // Common parameters that are filled in 1 time per recalculation of the whole page
    this.Paragraph       = null;
    this.Parent          = null;
    this.TopDocument     = null;
    this.TopIndex        = -1;   // The number of the container element (containing this paragraph), or the number of this paragraph in the topmost document
    this.PageAbs         = 0;
    this.ColumnAbs       = 0;
	this.InTable         = false;
    this.SectPr          = null; // settings of the section to which this paragraph belongs
	this.CondensedSpaces = false;
	this.BalanceSBDB     = false; // BalanceSingleByteDoubleByteWidth
	this.autoHyphenation = false;

	this.Fast            = false; // Whether the recalculation is fast
	
	this.alignState   = new CParagraphRecalculateStateAlign(this);
	this.counterState = new CParagraphRecalculateStateCounter(this);

    //
    this.Page            = 0;
    this.Line            = 0;
    this.Range           = 0;

    this.Ranges          = [];
    this.RangesCount     = 0;
	
	this.LineY = [];

    this.FirstItemOnLine = true;
	this.PrevItemFirst   = false;
    this.EmptyLine       = true;
    this.StartWord       = false;
    this.Word            = false;
    this.AddNumbering    = true;
    this.TextOnLine      = false;
    this.RangeSpaces     = [];

    this.BreakPageLine      = false; // A page (paragraph) break in this line
    this.UseFirstLine       = false;
    this.BreakPageLineEmpty = false;
    this.BreakRealPageLine  = false; // A document page break (not only of the paragraph) in this line
    this.BadLeftTab         = false; // A left tab to the right of the right border
	this.BreakLine          = false; // The line ended with a forced break
	this.LongWord           = false;

	this.ComplexFields = new AscWord.ParagraphComplexFieldStack();

	this.WordLen         = 0;
    this.SpaceLen        = 0;
    this.SpacesCount     = 0;
    this.LastTab         = new CParagraphRecalculateTabInfo();

    this.LineTextAscent  = 0;
    this.LineTextDescent = 0;
    this.LineTextAscent2 = 0;
    this.LineAscent      = 0;
    this.LineDescent     = 0;

    this.LineTop        = 0;
    this.LineBottom     = 0;
    this.LineTop2       = 0;
    this.LineBottom2    = 0;
    this.LinePrevBottom = 0;

    this.XRange = 0; // The initial horizontal position for this segment
    this.X      = 0; // The current horizontal position
    this.XEnd   = 0; // The horizontal limit value for the current segment

    this.Y      = 0; // The current vertical position

    this.XStart = 0; // The initial value for X on this page
    this.YStart = 0; // The initial value for Y on this page
    this.XLimit = 0; // The limit value for X on this page
    this.YLimit = 0; // The limit value for Y on this page

    this.NewPage  = false; // We move to a new page
    this.NewRange = false; // We move to a new segment
    this.End      = false;
    this.RangeY   = false; // The current line is moved along Y because of wrapping

    this.CurPos       = new AscWord.CParagraphContentPos();

    this.NumberingPos = new AscWord.CParagraphContentPos(); // The position of the element along with which the numbering goes
	
	this.MoveToLBP      = false; // Whether we make a break at the this.LineBreakPos position
	this.UpdateLBP      = true;  // A flag for the initial update of the break position in the segment
	this.LineBreakFirst = true;  // The last break position is the first element in the segment
	
	// The last position at which a segment or line break can be added if something does not fit (for example,
	// if a word does not fit, then we put the break before it)
	this.LineBreakPos   = new AscWord.CParagraphContentPos();
	
	this.LastItem        = null; // The last non-space element
	this.LastItemRun     = null; // The Run in which the last element LastItem lies
	this.LastHyphenItem  = null;
	this.lastAutoHyphen  = null; // The last element with a break that fitted in the segment together with a hyphen
	this.autoHyphenLimit = 0;
	this.hyphenationZone = 0;

    this.RunRecalcInfoLast  = null; // RecalcInfo of the last run
    this.RunRecalcInfoBreak = null; // RecalcInfo of the run on which the segment/line break occurred

    this.BaseLineOffset = 0;

    this.RecalcResult = 0x00;//recalcresult_NextElement;
	
	// The controlling object for recalculating a non-inline formula
	this.MathRecalcInfo = {
		Line : 0,    // The number of the line with which the formula starts on the current page
		Math : null  // The formula object itself
	};
	
    this.Footnotes                  = [];
	this.FootnotesRecalculateObject = null;

	this.Endnotes = [];

    // for ParaMath
    this.bMath_OneLine       = false;
    this.bMathWordLarge      = false;
    this.bEndRunToContent    = false;
    this.PosEndRun           = new AscWord.CParagraphContentPos();

    // parameters needed for calculating the split by operators
    // for the "extreme" operators/math objects in the line the corresponding Gap is zero
    this.OperGapRight        = 0;
    this.OperGapLeft         = 0;
    this.bPriorityOper       = true;  // whether there are operators with a high split priority in the content
    this.WrapIndent          = 0;     // WrapIndent is needed for comparison with the word length (when a word is split by Compare Oper): the width of the first line of the formula must not be less than WrapIndent
    this.bContainCompareOper = true;  // whether the current content contains operators with a high priority
    this.MathFirstItem       = true;  // the parameter is needed for a forced break
    this.bFirstLine          = false;

    this.bNoOneBreakOperator = true;  // before updating the position in the Run content, let us take into account whether there were break operators before (the check Word == false is not enough, since the formula may be inline and then the position need not be updated)
    this.bForcedBreak        = false;
    this.bInsideOper         = false; // we take into account whether there is a split inside the math object, so as not to accidentally insert at the end of the pre-operator (when Brk_Before == false)
    this.bOnlyForcedBreak    = false; // taken into account if a split is possible only by operators of higher levels => in this case a forced break can be done in the inner content
    this.bBreakBox           = false;

    //-----------------------------//
    this.bFastRecalculate    = false;
    this.bBreakPosInLWord    = true; // we update LineBreakPos (Set_LineBreakPos) for WordLarge. We do not update for an inline formula, there is more text before the formula, so as not to overwrite LineBreakPos and to set the split by those marks that were before the formula
    this.bContinueRecalc     = false;
    this.bMathRangeY         = false; // used to wrap the formula under the picture
    this.MathNotInline       = null;
}
CParagraphRecalculateStateWrap.prototype = Object.create(ParagraphRecalculateStateBase.prototype);
CParagraphRecalculateStateWrap.prototype.constructor = CParagraphRecalculateStateWrap;

CParagraphRecalculateStateWrap.prototype.getAlignState = function()
{
	return this.alignState;
};
CParagraphRecalculateStateWrap.prototype.getCounterState = function()
{
	return this.counterState;
};
CParagraphRecalculateStateWrap.prototype.Reset_Page = function(Paragraph, CurPage)
{
	this.Paragraph   = Paragraph;
	this.Parent      = Paragraph.Parent;
	this.TopDocument = Paragraph.Parent.GetTopDocumentContent();
	this.PageAbs     = Paragraph.GetAbsolutePage(CurPage);
	this.ColumnAbs   = Paragraph.GetAbsoluteColumn(CurPage);
	this.InTable     = Paragraph.IsTableCellContent();
	this.SectPr      = null;
	this.TopIndex    = -1;
	
	this.CondensedSpaces = Paragraph.IsCondensedSpaces();
	this.BalanceSBDB     = Paragraph.IsBalanceSingleByteDoubleByteWidth();
	
	let settings = this.getDocumentSettings();
	this.autoHyphenation = settings.isAutoHyphenation();
	this.autoHyphenLimit = settings.getConsecutiveHyphenLimit();
	this.hyphenationZone = AscCommon.TwipsToMM(settings.getHyphenationZone());
	
	if (settings.getCompatibilityMode() >= AscCommon.document_compatibility_mode_Word15)
		this.hyphenationZone = AscCommon.TwipsToMM(AscWord.DEFAULT_HYPHENATION_ZONE);
	
	this.Page               = CurPage;
	this.RunRecalcInfoLast  = (0 === CurPage ? null : Paragraph.Pages[CurPage - 1].EndInfo.RunRecalcInfo);
	this.RunRecalcInfoBreak = this.RunRecalcInfoLast;
	
	this.ComplexFields.resetPage(Paragraph, CurPage);
	this.alignState.ComplexFields.resetPage(Paragraph, CurPage);
	this.counterState.ComplexFields.resetPage(Paragraph, CurPage);
};
CParagraphRecalculateStateWrap.prototype.Reset_Line = function()
{
	this.RecalcResult = recalcresult_NextLine;
	
	this.EmptyLine         = true;
	this.BreakPageLine     = false;
	this.BreakLine         = false;
	this.LongWord          = false;
	this.End               = false;
	this.UseFirstLine      = false;
	this.BreakRealPageLine = false;
	this.BadLeftTab        = false
	this.TextOnLine        = false;
	
	this.LineTextAscent  = 0;
	this.LineTextAscent2 = 0;
	this.LineTextDescent = 0;
	this.LineAscent      = 0;
	this.LineDescent     = 0;
	
	this.NewPage      = false;
	this.ForceNewPage = false;
	this.ForceNewLine = false;
	this.ForceNewPageAfter = false;
	
	this.bMath_OneLine    = false;
	this.bMathWordLarge   = false;
	this.bEndRunToContent = false;
	this.PosEndRun        = new AscWord.CParagraphContentPos();
	this.Footnotes        = [];
	this.Endnotes         = [];
	
	this.OperGapRight        = 0;
	this.OperGapLeft         = 0;
	this.WrapIndent          = 0;
	this.MathFirstItem       = true;
	this.bContainCompareOper = true;
	this.bInsideOper         = false;
	this.bOnlyForcedBreak    = false;
	this.bBreakBox           = false;
	this.bNoOneBreakOperator = true;
	this.bFastRecalculate    = false;
	this.bForcedBreak        = false;
	this.bBreakPosInLWord    = true;
	
	this.MathNotInline = null;
	
	this.LineY.length = this.Line + 1;
	if (this.Line >= 0)
		this.LineY[this.Line] = this.Y;
};
CParagraphRecalculateStateWrap.prototype.resetRange = function(range)
{
	this.LastTab.Reset();
	
	this.BreakLine       = false;
	this.SpaceLen        = 0;
	this.WordLen         = 0;
	this.SpacesCount     = 0;
	this.Word            = false;
	this.FirstItemOnLine = true;
	this.StartWord       = false;
	this.NewRange        = false;
	this.X               = range.X;
	this.XEnd            = range.XEnd;
	this.XRange          = range.X;
	this.RangeSpaces     = [];
	
	this.MoveToLBP      = false;
	this.LineBreakPos   = new AscWord.CParagraphContentPos();
	this.LineBreakFirst = true;
	this.LastItem       = null;
	this.LastItemRun    = null;
	this.UpdateLBP      = true;
	this.LastHyphenItem = null;
	this.lastAutoHyphen = null;
	
	// for ParaMath
	this.bMath_OneLine    = false;
	this.bMathWordLarge   = false;
	this.bEndRunToContent = false;
	this.PosEndRun        = new AscWord.CParagraphContentPos();
	
	this.OperGapRight        = 0;
	this.OperGapLeft         = 0;
	this.WrapIndent          = 0;
	this.bContainCompareOper = true;
	this.bInsideOper         = false;
	this.bOnlyForcedBreak    = false;
	this.bBreakBox           = false;
	this.bNoOneBreakOperator = true;
	this.bForcedBreak        = false;
	this.bFastRecalculate    = false;
	this.bBreakPosInLWord    = true;
};
CParagraphRecalculateStateWrap.prototype.Set_LineBreakPos = function(PosObj, isFirstItemOnLine)
{
	this.LineBreakPos.Set(this.CurPos);
	this.LineBreakPos.Add(PosObj);
	this.LineBreakFirst = isFirstItemOnLine;
	this.ResetLastAutoHyphen();
};
CParagraphRecalculateStateWrap.prototype.getDocumentSettings = function()
{
	let logicDocument = this.Paragraph.GetLogicDocument();
	if (logicDocument && logicDocument.IsDocumentEditor())
		return logicDocument.getDocumentSettings();
	
	return AscWord.DEFAULT_DOCUMENT_SETTINGS;
};
CParagraphRecalculateStateWrap.prototype.isDocumentEditor = function()
{
	let logicDocument = this.Paragraph.GetLogicDocument();
	return (logicDocument && logicDocument.IsDocumentEditor());
};
CParagraphRecalculateStateWrap.prototype.getCompatibilityMode = function()
{
	return this.getDocumentSettings().getCompatibilityMode();
};
CParagraphRecalculateStateWrap.prototype.getXLimit = function()
{
	// TODO: When we move the whole calculation into this class (from Run.Recalculate_Range),
	//       calculate this value right when XEnd changes and replace the call with a simple this.XEnd
	return this.Paragraph.IsUseXLimit() ? this.XEnd : MEASUREMENT_MAX_MM_VALUE * 10;
};
CParagraphRecalculateStateWrap.prototype.ResetLastAutoHyphen = function()
{
	if (!this.LastHyphenItem)
		return;
	
	this.LastHyphenItem.SetTemporaryHyphenAfter(false);
	this.LastHyphenItem = null;
};
CParagraphRecalculateStateWrap.prototype.checkLastAutoHyphen = function()
{
	if (!this.isAutoHyphenation())
		return;
	
	this.ResetLastAutoHyphen();
	let lastItem = this.LastItem;
	if (!lastItem || lastItem !== this.lastAutoHyphen)
		return;
	
	if (this.isExceedConsecutiveAutoHyphenLimit())
		return;
	
	this.LastHyphenItem = lastItem;
	lastItem.SetTemporaryHyphenAfter(true);
};
CParagraphRecalculateStateWrap.prototype.Set_NumberingPos = function(PosObj, Item)
{
	this.NumberingPos.Set(this.CurPos);
	this.NumberingPos.Add(PosObj);
	
	this.Paragraph.Numbering.Pos  = this.NumberingPos;
	this.Paragraph.Numbering.Item = Item;
};
CParagraphRecalculateStateWrap.prototype.Update_CurPos = function(PosObj, Depth)
{
	this.CurPos.Update(PosObj, Depth);
};
CParagraphRecalculateStateWrap.prototype.Reset_Ranges = function()
{
	this.Ranges      = [];
	this.RangesCount = 0;
};
CParagraphRecalculateStateWrap.prototype.Reset_RunRecalcInfo = function()
{
	this.RunRecalcInfoBreak = this.RunRecalcInfoLast;
};
CParagraphRecalculateStateWrap.prototype.Reset_MathRecalcInfo = function()
{
	this.bContinueRecalc = false;
};
CParagraphRecalculateStateWrap.prototype.Restore_RunRecalcInfo = function()
{
	this.RunRecalcInfoLast = this.RunRecalcInfoBreak;
};
/**
 * @param {?CNumPr} numPr
 * @param {?CNumPr} prevNumPr - the numbering before a tracked change
 * @param {number} reviewType - of the paragraph mark
 * @param {boolean} isHideReviewMarkup - the editable final view, it shows the numbers of the final text only
 * @returns {boolean}
 */
CParagraphRecalculateStateWrap.prototype.private_IsNumberingShown = function(numPr, prevNumPr, reviewType, isHideReviewMarkup)
{
	if (isHideReviewMarkup)
		return !!numPr && reviewtype_Remove !== reviewType;

	return !!numPr || (!!prevNumPr && reviewtype_Add !== reviewType);
};
CParagraphRecalculateStateWrap.prototype.Recalculate_Numbering = function(Item, Run, ParaPr, _X)
{
	var CurPage = this.Page, CurLine = this.Line, CurRange = this.Range;
	var Para    = this.Paragraph;
	var X       = _X, LineAscent = this.LineAscent;
	
	// If numbering needs to be added and it can be added on the current element, then add it
	var NumberingItem = Para.Numbering;
	var NumberingType = Para.Numbering.Type;
	
	if (para_Numbering === NumberingType)
	{
		var oReviewInfo = this.Paragraph.GetReviewInfo();
		var nReviewType = this.Paragraph.GetReviewType();
		
		var isHavePrChange = this.Paragraph.HavePrChange();
		var oPrevNumPr     = this.Paragraph.GetPrChangeNumPr();
		
		var NumPr = ParaPr.NumPr;
		
		if (!NumPr || !NumPr.IsValid())
			NumPr = undefined;
		
		if (!oPrevNumPr || !oPrevNumPr.IsValid())
		{
			oPrevNumPr = undefined;
		}
		else
		{
			oPrevNumPr = oPrevNumPr.Copy();
			if (undefined === oPrevNumPr.Lvl)
				oPrevNumPr.Lvl = 0;
		}
		
		var isHaveNumbering = false;
		if ((undefined === Para.Get_SectionPr() || true !== Para.IsEmpty()) && (NumPr || oPrevNumPr))
		{
			isHaveNumbering = true;
		}
		
		// Euro-Office: the editable final view shows the numbers of the final text only
		// (deleted list items are not counted, no struck-out old numbers)
		let isHideReviewMarkup = Para.IsReviewMarkupHidden();
		
		if (!isHaveNumbering || !this.private_IsNumberingShown(NumPr, oPrevNumPr, nReviewType, isHideReviewMarkup))
		{
			// This way we reset all calculated widths of this element
			NumberingItem.Measure(g_oTextMeasurer, undefined);
		}
		else
		{
			var oSavedNumberingValues = this.Paragraph.GetSavedNumberingValues();
			var arrSavedNumInfo       = oSavedNumberingValues ? oSavedNumberingValues.NumInfo : null;
			var arrSavedPrevNumInfo   = oSavedNumberingValues ? oSavedNumberingValues.PrevNumInfo : null;
			
			var oNumbering = Para.Parent.GetNumbering();
			
			var oNumLvl  = null;
			let nNumSuff = Asc.c_oAscNumberingSuff.None;
			
			if (NumPr)
			{
				oNumLvl  = oNumbering.GetNum(NumPr.NumId).GetLvl(NumPr.Lvl);
				nNumSuff = oNumLvl.GetSuff();
			}
			else if (oPrevNumPr)
			{
				// MSWord uses tab instead of suff from PrevNum (74525)
				oNumLvl  = oNumbering.GetNum(oPrevNumPr.NumId).GetLvl(oPrevNumPr.Lvl);
				nNumSuff = Asc.c_oAscNumberingSuff.Tab;
			}
			
			var oNumTextPr = Para.GetNumberingTextPr();
			var nNumJc     = oNumLvl.GetJc();
			
			// Only the width of the numbering characters is measured here, without the suffix
			if (isHideReviewMarkup)
			{
				var arrNumInfo = arrSavedNumInfo ? arrSavedNumInfo : Para.Parent.CalculateNumberingValues(Para, NumPr, true);
				NumberingItem.Measure(g_oTextMeasurer, oNumbering, oNumTextPr, Para.Get_Theme(), arrNumInfo[0], NumPr);
			}
			else if ((!isHavePrChange && NumPr) || (oPrevNumPr && NumPr && oPrevNumPr.NumId === NumPr.NumId && oPrevNumPr.Lvl === NumPr.Lvl))
			{
				var arrNumInfo = arrSavedNumInfo ? arrSavedNumInfo : Para.Parent.CalculateNumberingValues(Para, NumPr, true);
				var nLvl       = NumPr.Lvl;
				
				var arrRelatedLvls = oNumLvl.GetRelatedLvlList();
				var isEqual        = true;
				for (var nLvlIndex = 0, nLvlsCount = arrRelatedLvls.length; nLvlIndex < nLvlsCount; ++nLvlIndex)
				{
					var nTempLvl = arrRelatedLvls[nLvlIndex];
					if (arrNumInfo[0][nTempLvl] !== arrNumInfo[1][nTempLvl])
					{
						isEqual = false;
						break;
					}
				}
				
				if (!isEqual)
				{
					if (reviewtype_Common === nReviewType)
					{
						NumberingItem.Measure(g_oTextMeasurer, oNumbering, oNumTextPr, Para.Get_Theme(), arrNumInfo[0], NumPr, arrNumInfo[1], NumPr);
					}
					else
					{
						if (reviewtype_Remove === nReviewType && oReviewInfo.GetPrevAdded())
						{
							NumberingItem.Measure(g_oTextMeasurer, oNumbering, oNumTextPr, Para.Get_Theme(), undefined, undefined, undefined, undefined);
						}
						else if (reviewtype_Remove === nReviewType)
						{
							NumberingItem.Measure(g_oTextMeasurer, oNumbering, oNumTextPr, Para.Get_Theme(), undefined, undefined, arrNumInfo[1], NumPr);
						}
						else
						{
							NumberingItem.Measure(g_oTextMeasurer, oNumbering, oNumTextPr, Para.Get_Theme(), arrNumInfo[0], NumPr, undefined, undefined);
						}
					}
				}
				else
				{
					if (reviewtype_Remove === nReviewType)
						NumberingItem.Measure(g_oTextMeasurer, oNumbering, oNumTextPr, Para.Get_Theme(), undefined, undefined, arrNumInfo[1], NumPr);
					else
						NumberingItem.Measure(g_oTextMeasurer, oNumbering, oNumTextPr, Para.Get_Theme(), arrNumInfo[0], NumPr);
				}
			}
			else if (oPrevNumPr && !NumPr)
			{
				var arrNumInfo2 = arrSavedPrevNumInfo ? arrSavedPrevNumInfo : Para.Parent.CalculateNumberingValues(Para, oPrevNumPr, true);
				NumberingItem.Measure(g_oTextMeasurer, oNumbering, oNumTextPr, Para.Get_Theme(), undefined, undefined, arrNumInfo2[1], oPrevNumPr);
			}
			else if (isHavePrChange && !oPrevNumPr && NumPr)
			{
				if (reviewtype_Remove === nReviewType)
				{
					NumberingItem.Measure(g_oTextMeasurer, oNumbering, oNumTextPr, Para.Get_Theme(), undefined, undefined, undefined, undefined);
				}
				else
				{
					var arrNumInfo = arrSavedNumInfo ? arrSavedNumInfo : Para.Parent.CalculateNumberingValues(Para, NumPr, true);
					NumberingItem.Measure(g_oTextMeasurer, oNumbering, oNumTextPr, Para.Get_Theme(), arrNumInfo[0], NumPr, undefined, undefined);
				}
			}
			else if (oPrevNumPr && NumPr)
			{
				var arrNumInfo  = arrSavedNumInfo ? arrSavedNumInfo : Para.Parent.CalculateNumberingValues(Para, NumPr, true);
				var arrNumInfo2 = arrSavedPrevNumInfo ? arrSavedPrevNumInfo : Para.Parent.CalculateNumberingValues(Para, oPrevNumPr, true);
				
				var isEqual = false;
				if (arrNumInfo[0][NumPr.Lvl] === arrNumInfo[1][oPrevNumPr.Lvl])
				{
					var oSourceNumLvl = oNumbering.GetNum(oPrevNumPr.NumId).GetLvl(oPrevNumPr.Lvl);
					var oFinalNumLvl  = oNumbering.GetNum(NumPr.NumId).GetLvl(NumPr.Lvl);
					
					isEqual = oSourceNumLvl.IsSimilar(oFinalNumLvl);
					if (isEqual)
					{
						var arrRelatedLvls = oSourceNumLvl.GetRelatedLvlList();
						for (var nLvlIndex = 0, nLvlsCount = arrRelatedLvls.length; nLvlIndex < nLvlsCount; ++nLvlIndex)
						{
							var nTempLvl = arrRelatedLvls[nLvlIndex];
							if (arrNumInfo[0][nTempLvl] !== arrNumInfo[1][nTempLvl])
							{
								isEqual = false;
								break;
							}
						}
					}
				}
				
				if (isEqual)
				{
					NumberingItem.Measure(g_oTextMeasurer, oNumbering, oNumTextPr, Para.Get_Theme(), arrNumInfo[0], NumPr);
				}
				else
				{
					if (reviewtype_Remove === nReviewType)
						NumberingItem.Measure(g_oTextMeasurer, oNumbering, oNumTextPr, Para.Get_Theme(), undefined, undefined, arrNumInfo2[1], oPrevNumPr);
					else if (reviewtype_Add === nReviewType)
						NumberingItem.Measure(g_oTextMeasurer, oNumbering, oNumTextPr, Para.Get_Theme(), arrNumInfo[0], NumPr, undefined, undefined);
					else
						NumberingItem.Measure(g_oTextMeasurer, oNumbering, oNumTextPr, Para.Get_Theme(), arrNumInfo[0], NumPr, arrNumInfo2[1], oPrevNumPr);
				}
			}
			else
			{
				// This should never happen
			}
			
			// When calculating the line height, if we have a paragraph with a list, the size of the character
			// in the list affects only the line height above the baseline, but does not affect the line height
			// below the baseline.
			if (LineAscent < NumberingItem.Height)
				LineAscent = NumberingItem.Height;
			
			switch (nNumJc)
			{
				case AscCommon.align_Right:
				{
					NumberingItem.WidthVisible = 0;
					break;
				}
				case AscCommon.align_Center:
				{
					NumberingItem.WidthVisible = NumberingItem.WidthNum / 2;
					break;
				}
				case AscCommon.align_Left:
				default:
				{
					NumberingItem.WidthVisible = NumberingItem.WidthNum;
					break;
				}
			}
			
			X += NumberingItem.WidthVisible;
			
			if (oNumLvl.IsLegacy())
			{
				var nLegacySpace  = AscCommon.TwipsToMM(oNumLvl.GetLegacySpace());
				var nLegacyIndent = AscCommon.TwipsToMM(oNumLvl.GetLegacyIndent());
				var nNumWidth     = NumberingItem.WidthNum;
				
				NumberingItem.WidthSuff = Math.max(nNumWidth, nLegacyIndent, nNumWidth + nLegacySpace) - nNumWidth;
			}
			else
			{
				switch (nNumSuff)
				{
					case Asc.c_oAscNumberingSuff.None:
					{
						// Do nothing
						break;
					}
					case Asc.c_oAscNumberingSuff.Space:
					{
						var OldTextPr = g_oTextMeasurer.GetTextPr();
						
						
						var Theme = Para.Get_Theme();
						g_oTextMeasurer.SetTextPr(oNumTextPr, Theme);
						g_oTextMeasurer.SetFontSlot(AscWord.fontslot_ASCII);
						NumberingItem.WidthSuff = g_oTextMeasurer.Measure(" ").Width;
						g_oTextMeasurer.SetTextPr(OldTextPr, Theme);
						break;
					}
					case Asc.c_oAscNumberingSuff.Tab:
					{
						NumberingItem.WidthSuff = Para.private_RecalculateGetTabPos(this, X, ParaPr, CurPage, true).TabWidth;
						break;
					}
				}
			}
			
			NumberingItem.Width = NumberingItem.WidthNum;
			NumberingItem.WidthVisible += NumberingItem.WidthSuff;
			
			X += NumberingItem.WidthSuff;
		}
	}
	else if (para_PresentationNumbering === NumberingType)
	{
		var Level  = Para.PresentationPr.Level;
		var Bullet = Para.PresentationPr.Bullet;
		
		var BulletNum = Para.GetBulletNum();
		if (BulletNum === null)
		{
			BulletNum = 1;
		}
		// Find the settings for the first text element
		var FirstTextPr = Para.Get_FirstTextPr2();
		
		
		if (Bullet.IsAlpha())
		{
			if (BulletNum > 780)
			{
				BulletNum = (BulletNum % 780);
			}
		}
		if (BulletNum > 32767)
		{
			BulletNum = (BulletNum % 32767);
		}
		
		
		NumberingItem.Bullet    = Bullet;
		NumberingItem.BulletNum = BulletNum;
		NumberingItem.Measure(g_oTextMeasurer, FirstTextPr, Para.Get_Theme(), Para.Get_ColorMap());
		
		
		if (!Bullet.IsNone())
		{
			if (ParaPr.Ind.FirstLine < 0)
				NumberingItem.WidthVisible = Math.max(NumberingItem.Width, Para.Pages[CurPage].X + ParaPr.Ind.Left + ParaPr.Ind.FirstLine - X, Para.Pages[CurPage].X + ParaPr.Ind.Left - X);
			else
				NumberingItem.WidthVisible = Math.max(Para.Pages[CurPage].X + ParaPr.Ind.Left + NumberingItem.Width - X, Para.Pages[CurPage].X + ParaPr.Ind.Left + ParaPr.Ind.FirstLine - X, Para.Pages[CurPage].X + ParaPr.Ind.Left - X);
		}
		
		X += NumberingItem.WidthVisible;
	}
	
	// Fill in the reverse data in the numbering element
	NumberingItem.Item       = Item;
	NumberingItem.Run        = Run;
	NumberingItem.Line       = CurLine;
	NumberingItem.Range      = CurRange;
	NumberingItem.LineAscent = LineAscent;
	NumberingItem.Page       = CurPage;
	
	return X;
};
CParagraphRecalculateStateWrap.prototype.IsFast = function()
{
	return this.Fast;
};
CParagraphRecalculateStateWrap.prototype.AddFootnoteReference = function(oFootnoteReference, oPos)
{
	// Links can be added several times if the line is split into several ranges
	for (var nIndex = 0, nCount = this.Footnotes.length; nIndex < nCount; ++nIndex)
	{
		if (this.Footnotes[nIndex].FootnoteReference === oFootnoteReference)
			return;
	}

	this.Footnotes.push({FootnoteReference : oFootnoteReference, Pos : oPos});
};
CParagraphRecalculateStateWrap.prototype.GetFootnoteReferencesCount = function(oFootnoteReference, isAllowCustom)
{
	var _isAllowCustom = (true === isAllowCustom ? true : false);

	// If this link was already added in the line, then look for how many elements there were before it; if it was not added,
	// then just return the number of links. Links with the CustomMarkFollows flag are not counted

	var nRefsCount = 0;
	for (var nIndex = 0, nCount = this.Footnotes.length; nIndex < nCount; ++nIndex)
	{
		if (this.Footnotes[nIndex].FootnoteReference === oFootnoteReference)
			return nRefsCount;

		if (true === _isAllowCustom || true !== this.Footnotes[nIndex].FootnoteReference.IsCustomMarkFollows())
			nRefsCount++;
	}

	return nRefsCount;
};
CParagraphRecalculateStateWrap.prototype.AddEndnoteReference = function(oEndnoteReference, oPos)
{
	for (var nIndex = 0, nCount = this.Endnotes.length; nIndex < nCount; ++nIndex)
	{
		if (this.Endnotes[nIndex].EndnoteReference === oEndnoteReference)
			return;
	}

	this.Endnotes.push({EndnoteReference : oEndnoteReference, Pos : oPos});
};
CParagraphRecalculateStateWrap.prototype.GetEndnoteReferenceNumber = function(oEndnoteReference)
{
	if (this.Endnotes.length <= 0 || this.Endnotes[0].EndnoteReference === oEndnoteReference)
		return -1;

	var nRefsCount = 0;
	for (var nIndex = 0, nCount = this.Endnotes.length; nIndex < nCount; ++nIndex)
	{
		if (this.Endnotes[nIndex].EndnoteReference === oEndnoteReference)
			return (this.Endnotes[0].EndnoteReference.Number + nRefsCount);

		if (true !== this.Endnotes[nIndex].EndnoteReference.IsCustomMarkFollows())
			nRefsCount++;
	}

	return (this.Endnotes[0].EndnoteReference.Number + nRefsCount);
};
CParagraphRecalculateStateWrap.prototype.GetEndnoteReferenceCount = function()
{
	return this.Endnotes.length;
};
CParagraphRecalculateStateWrap.prototype.SetFast = function(bValue)
{
	this.Fast = bValue;
};
CParagraphRecalculateStateWrap.prototype.IsFastRecalculate = function()
{
	return this.Fast;
};
CParagraphRecalculateStateWrap.prototype.isFastRecalculation = function()
{
	return this.Fast;
};
CParagraphRecalculateStateWrap.prototype.GetPageAbs = function()
{
	return this.PageAbs;
};
CParagraphRecalculateStateWrap.prototype.GetColumnAbs = function()
{
	return this.ColumnAbs;
};
CParagraphRecalculateStateWrap.prototype.GetCurrentContentPos = function(nPos)
{
	var oContentPos = this.CurPos.Copy();
	oContentPos.Set(this.CurPos);
	oContentPos.Add(nPos);
	return oContentPos;
};
CParagraphRecalculateStateWrap.prototype.SaveFootnotesInfo = function()
{
	var oTopDocument = this.TopDocument;
	if (oTopDocument instanceof CDocument)
		this.FootnotesRecalculateObject = oTopDocument.Footnotes.SaveRecalculateObject(this.PageAbs, this.ColumnAbs);
};
CParagraphRecalculateStateWrap.prototype.LoadFootnotesInfo = function()
{
	var oTopDocument = this.TopDocument;
	if (oTopDocument instanceof CDocument && this.FootnotesRecalculateObject)
		oTopDocument.Footnotes.LoadRecalculateObject(this.PageAbs, this.ColumnAbs, this.FootnotesRecalculateObject);
};
CParagraphRecalculateStateWrap.prototype.IsInTable = function()
{
	return this.InTable;
};
CParagraphRecalculateStateWrap.prototype.GetSectPr = function()
{
	if (null === this.SectPr && this.Paragraph)
		this.SectPr = this.Paragraph.Get_SectPr();

	return this.SectPr;
};
CParagraphRecalculateStateWrap.prototype.GetTopDocument = function()
{
	return this.TopDocument;
};
CParagraphRecalculateStateWrap.prototype.GetTopIndex = function()
{
	if (-1 === this.TopIndex)
	{
		var arrPos = this.Paragraph.GetDocumentPositionFromObject();
		if (arrPos.length > 0)
			this.TopIndex = arrPos[0].Position;
	}

	return this.TopIndex;
};
CParagraphRecalculateStateWrap.prototype.ResetMathRecalcInfo = function()
{
	this.MathRecalcInfo.Line = 0;
	this.MathRecalcInfo.Math = null;
};
CParagraphRecalculateStateWrap.prototype.SetMathRecalcInfo = function(line, math)
{
	this.MathRecalcInfo.Line = line;
	this.MathRecalcInfo.Math = math;
};
CParagraphRecalculateStateWrap.prototype.resetToMathFirstLine = function()
{
	this.Line = this.MathRecalcInfo.Line;
	this.Y    = this.LineY[this.Line];
	return this.Line;
};
CParagraphRecalculateStateWrap.prototype.GetMathRecalcInfoObject = function()
{
	return this.MathRecalcInfo.Math;
};
CParagraphRecalculateStateWrap.prototype.SetMathRecalcInfoObject = function(oMath)
{
	this.MathRecalcInfo.Math = oMath;
};
CParagraphRecalculateStateWrap.prototype.IsCondensedSpaces = function()
{
	return this.CondensedSpaces;
};
CParagraphRecalculateStateWrap.prototype.IsBalanceSingleByteDoubleByteWidth = function(oRun, nPos)
{
	if (this.BalanceSBDB)
	{
		let oParaPos = this.Paragraph.GetPosByElement(oRun);
		if (!oParaPos)
			return true;

		oParaPos.Add(nPos);

		let oRunElements = new CParagraphRunElements(oParaPos, 1, null);
		this.Paragraph.GetPrevRunElements(oRunElements);
		let arrElements = oRunElements.GetElements();
		if (arrElements.length <= 0)
			return true;

		let oItem = arrElements[0];
		if (!oItem || para_Text !== oItem.Type || AscCommon.isEastAsianScript(oItem.Value))
			return true;

		oParaPos.Update(nPos + 1, oParaPos.GetDepth());

		oRunElements = new CParagraphRunElements(oParaPos, 1, null);
		this.Paragraph.GetNextRunElements(oRunElements);
		arrElements = oRunElements.GetElements();
		if (arrElements.length <= 0)
			return true;

		oItem = arrElements[0];
		return (!oItem || para_Text !== oItem.Type || AscCommon.isEastAsianScript(oItem.Value));
	}

	return false;
};
CParagraphRecalculateStateWrap.prototype.AddCondensedSpaceToRange = function(oSpace)
{
	this.RangeSpaces.push(oSpace);
	oSpace.ResetCondensedWidth();
};
/**
 * Check whether the given content width fits in the given range
 * @param x {number} - current position
 * @param width {number} - width of the checked interval
 * @returns {boolean}
 */
CParagraphRecalculateStateWrap.prototype.isFitOnLine = function(x, width)
{
	let xLimit = this.getXLimit();
	if (x + width <= xLimit)
		return true;
	
	return this.tryCondenseSpaces(x, xLimit, width);
};
/**
 * Try to compress the spaces by
 * @param x {number} - current position
 * @param xLimit {number} - limit position
 * @param width {number} - width of the checked interval
 * @returns {boolean}
 */
CParagraphRecalculateStateWrap.prototype.tryCondenseSpaces = function(x, xLimit, width)
{
	if (!this.CondensedSpaces)
		return false;
	
	var nKoef = 1 - 0.25 * (Math.min(12.5, width) / 12.5);

	var nSumSpaces = 0;
	for (var nIndex = 0, nCount = this.RangeSpaces.length; nIndex < nCount; ++nIndex)
	{
		nSumSpaces += this.RangeSpaces[nIndex].WidthOrigin / AscWord.TEXTWIDTH_DIVIDER;
	}

	var nSpace = nSumSpaces * (1 - nKoef);
	if (x - nSpace + width < xLimit)
	{
		for (var nIndex = 0, nCount = this.RangeSpaces.length; nIndex < nCount; ++nIndex)
		{
			this.RangeSpaces[nIndex].SetCondensedWidth(nKoef);
		}

		return true;
	}
	else
	{
		for (var nIndex = 0, nCount = this.RangeSpaces.length; nIndex < nCount; ++nIndex)
		{
			this.RangeSpaces[nIndex].ResetCondensedWidth();
		}
	}

	return false;
};
CParagraphRecalculateStateWrap.prototype.CheckUpdateLBP = function(nInRunPos)
{
	 if (this.UpdateLBP)
	 {
		 this.UpdateLBP = false;
		 this.LineBreakPos.Set(this.CurPos);
		 this.LineBreakPos.Add(nInRunPos);
	 }
};
CParagraphRecalculateStateWrap.prototype.IsNeedShapeFirstWord = function(nCurLine)
{
	let arrLines = this.Paragraph.Lines;

	return (0 !== nCurLine
		&& arrLines.length > nCurLine
		&& arrLines[nCurLine - 1].Info & paralineinfo_LongWord);
};
CParagraphRecalculateStateWrap.prototype.IsLastElementInWord = function(oRun, nPos)
{
	let oItem = oRun.GetElement(nPos)
	if (!oItem)
		return false;

	if (oItem.IsSpaceAfter())
		return true;

	let oParent      = oRun.GetParent();
	let nInParentPos = oRun.GetPosInParent(oParent);
	if (!oParent || -1 === nInParentPos)
		return false;

	let oNextItem  = oRun.GetElement(nPos + 1);
	let nParentLen = oParent.GetElementsCount();
	while (!oNextItem && nInParentPos < nParentLen - 1)
	{
		oRun = oParent.GetElement(++nInParentPos);
		if (!oRun || !(oRun instanceof ParaRun))
			return true;

		oNextItem = oRun.GetElement(0);
	}

	return (!oNextItem || !oNextItem.IsText());
};
CParagraphRecalculateStateWrap.prototype.isAutoHyphenation = function()
{
	return this.autoHyphenation;
};
CParagraphRecalculateStateWrap.prototype.getAutoHyphenLimit = function()
{
	return this.autoHyphenLimit;
};
CParagraphRecalculateStateWrap.prototype.getHyphenationZone = function()
{
	return this.hyphenationZone;
};
CParagraphRecalculateStateWrap.prototype.onEndRecalculateLineRange = function()
{
	// We get here if we finished recalculating the range forcibly, and not because some element did not fit
	// (line break or end of paragraph)
	this.ResetLastAutoHyphen();
};
/**
 * Get the hyphen width if the word can be split at this element
 * @returns {number}
 */
CParagraphRecalculateStateWrap.prototype.getAutoHyphenWidth = function(item, run)
{
	if (!this.isAutoHyphenation() || !item || !item.IsText() || !item.isHyphenAfter())
		return 0;
	
	let textPr = run.Get_CompiledPr(false);
	let fontInfo = textPr.GetFontInfo(AscWord.fontslot_ASCII);
	return AscFonts.GetGraphemeWidth(AscCommon.g_oTextMeasurer.GetGraphemeByUnicode(0x002D, fontInfo.Name, fontInfo.Style)) * textPr.FontSize;
};
/**
 * Check whether a mandatory line break is needed after calculating one range
 * @returns {boolean}
 */
CParagraphRecalculateStateWrap.prototype.isForceLineBreak = function()
{
	return (this.ForceNewPage
		|| this.ForceNewPageAfter
		|| this.NewPage
		|| this.ForceNewLine
		|| this.LastHyphenItem);
};
CParagraphRecalculateStateWrap.prototype.isExceedConsecutiveAutoHyphenLimit = function()
{
	let limit = this.getAutoHyphenLimit();
	if (!limit)
		return false;
	
	let lines   = this.Paragraph.Lines;
	let curLine = this.Line - 1;
	
	while (curLine >= 0 && lines[curLine].Info & paralineinfo_AutoHyphen)
		--curLine;
	
	++curLine;
	
	return this.Line - curLine >= limit;
};
CParagraphRecalculateStateWrap.prototype.canPlaceAutoHyphenAfter = function(runItem)
{
	return (this.isAutoHyphenation()
		&& !this.isExceedConsecutiveAutoHyphenLimit()
		&& runItem.isHyphenAfter());
};
CParagraphRecalculateStateWrap.prototype.checkHyphenationZone = function(x)
{
	// We do it like MSWord (verified in the 2019 version):
	// measure how much is already occupied on the current line from the start of the line, add this value to the left margin of the document
	// and subtract it from the position of the paragraph's right margin. If the resulting value is greater than hyphenationZone, then hyphenation
	// is allowed.
	// The scheme is a bit strange, since we measure the distance from the left edge of the paragraph, but add it to the left margin,
	// so when the paragraph is shifted left or right as a whole (the same change of the left and right indents)
	// the splitting can happen differently, although the paragraph width does not change
	
	let paraPr = this.Paragraph.Get_CompiledPr2(false).ParaPr;
	
	let shift = paraPr.Ind.Left;
	if (this.UseFirstLine)
		shift += paraPr.Ind.FirstLine;
	
	return x - shift < this.XLimit - this.getHyphenationZone();
};
AscWord.ParagraphRecalculationWrapState = CParagraphRecalculateStateWrap;

function CParagraphRecalculateStateCounter(wrapState)
{
	this.wrapState   = wrapState;
    this.Paragraph   = undefined;
    this.Range       = undefined;
    this.Word        = false;
    this.SpaceLen    = 0;
    this.SpacesCount = 0;

    this.Words       = 0;
    this.Spaces      = 0;
    this.Letters     = 0;
    this.SpacesSkip  = 0;
    this.LettersSkip = 0;

    this.ComplexFields = new AscWord.ParagraphComplexFieldStack();
}
CParagraphRecalculateStateCounter.prototype.Reset = function(Paragraph, Range)
{
	this.Paragraph   = Paragraph;
	this.Range       = Range;
	this.Word        = false;
	this.SpaceLen    = 0;
	this.SpacesCount = 0;

	this.Words       = 0;
	this.Spaces      = 0;
	this.Letters     = 0;
	this.SpacesSkip  = 0;
	this.LettersSkip = 0;
	
	this.ParaEnd   = false;
	this.LineBreak = false;
};
CParagraphRecalculateStateCounter.prototype.isFastRecalculation = function()
{
	return this.wrapState.isFastRecalculation();
};

function CParagraphRecalculateStateAlign(wrapState)
{
	this.wrapState     = wrapState;
    this.X             = 0; // Current horizontal position
    this.Y             = 0; // Current vertical position
    this.XEnd          = 0; // Limit horizontal position
    this.JustifyWord   = 0; // Additional width of characters
    this.JustifySpace  = 0; // Additional width of spaces
    this.SpacesCounter = 0; // Counter of spaces with additional width (so that spaces at the end of the line are not touched)
    this.SpacesSkip    = 0; // Number of spaces we skip at the beginning of the line
    this.LettersSkip   = 0; // Number of letters we skip (because of a tab)
    this.LastW         = 0; // Width of the last element (needed for positioning the picture)
    this.Paragraph     = undefined;
    this.RecalcResult  = 0x00;//recalcresult_NextElement;

    this.Y0            = 0; // Top boundary of the line
    this.Y1            = 0; // Bottom boundary of the line

    this.CurPage       = 0;
    this.PageY         = 0;
    this.PageX         = 0;

    this.RecalcFast    = false; // If the recalculation is fast, we do not touch any "floating" objects
    this.RecalcFast2   = false; // Second variant of fast recalculation

	this.ComplexFields = new AscWord.ParagraphComplexFieldStack();
}
CParagraphRecalculateStateAlign.prototype.IsFastRangeRecalc = function()
{
	return this.RecalcFast;
};
CParagraphRecalculateStateAlign.prototype.getLogicDocument = function()
{
	return this.wrapState.Paragraph.GetLogicDocument();
};
CParagraphRecalculateStateAlign.prototype.getDocumentSettings = function()
{
	let logicDocument = this.Paragraph.GetLogicDocument();
	if (logicDocument && logicDocument.IsDocumentEditor())
		return logicDocument.getDocumentSettings();
	
	return AscWord.DEFAULT_DOCUMENT_SETTINGS;
};
CParagraphRecalculateStateAlign.prototype.getCompatibilityMode = function()
{
	return this.getDocumentSettings().getCompatibilityMode();
};
CParagraphRecalculateStateAlign.prototype.getLineTop = function()
{
	let p = this.Paragraph;
	return p.Pages[this.wrapState.Page].Y + p.Lines[this.wrapState.Line].Top;
};
CParagraphRecalculateStateAlign.prototype.getLineBottom = function()
{
	let p = this.Paragraph;
	return p.Pages[this.wrapState.Page].Y + p.Lines[this.wrapState.Line].Bottom;
};
CParagraphRecalculateStateAlign.prototype.isParagraphStartFromNewPage = function()
{
	return this.Paragraph.IsStartFromNewPage();
};


function CParagraphRecalculateStateInfo()
{
	ParagraphRecalculateStateBase.call(this);
	this.fast          = false;
    this.Comments      = [];
    this.ComplexFields = [];
	this.PermRanges    = [];
}
CParagraphRecalculateStateInfo.prototype = Object.create(ParagraphRecalculateStateBase.prototype);
CParagraphRecalculateStateInfo.prototype.constructor = CParagraphRecalculateStateInfo;
CParagraphRecalculateStateInfo.prototype.setFast = function(isFast)
{
	this.fast = isFast;
};
CParagraphRecalculateStateInfo.prototype.isFastRecalculation = function()
{
	return this.fast;
};
CParagraphRecalculateStateInfo.prototype.Reset = function(prevInfo)
{
	this.Comments      = [];
	this.ComplexFields = [];
	this.PermRanges    = [];
	
	if (!prevInfo)
		return;
	
	if (prevInfo.Comments)
		this.Comments = prevInfo.Comments.slice();

	if (prevInfo.ComplexFields)
	{
		for (let index = 0, count = prevInfo.ComplexFields.length; index < count; ++index)
		{
			this.ComplexFields[index] = prevInfo.ComplexFields[index].Copy();
		}
	}
	
	if (prevInfo.PermRanges)
		this.PermRanges = prevInfo.PermRanges.slice();
};
CParagraphRecalculateStateInfo.prototype.AddComment = function(Id)
{
	this.Comments.push(Id);
};
CParagraphRecalculateStateInfo.prototype.RemoveComment = function(Id)
{
	var CommentsLen = this.Comments.length;
	for (var CurPos = 0; CurPos < CommentsLen; CurPos++)
	{
		if (this.Comments[CurPos] === Id)
		{
			this.Comments.splice(CurPos, 1);
			break;
		}
	}
};
CParagraphRecalculateStateInfo.prototype.addPermRange = function(rangeId)
{
	this.PermRanges.push(rangeId);
};
CParagraphRecalculateStateInfo.prototype.removePermRange = function(rangeId)
{
	let pos = this.PermRanges.indexOf(rangeId);
	if (-1 === pos)
		return;
	
	if (this.PermRanges.length - 1 === pos)
		--this.PermRanges.length;
	else
		this.PermRanges.splice(pos, 1);
};
CParagraphRecalculateStateInfo.prototype.processFieldChar = function(oFieldChar)
{
	if (!oFieldChar || !oFieldChar.IsUse())
		return;

	var oComplexField = oFieldChar.GetComplexField();

	if (oFieldChar.IsBegin())
	{
		this.ComplexFields.push(new CComplexFieldStatePos(oComplexField, true));
	}
	else if (oFieldChar.IsSeparate())
	{
		for (var nIndex = 0, nCount = this.ComplexFields.length; nIndex < nCount; ++nIndex)
		{
			if (oComplexField === this.ComplexFields[nIndex].ComplexField)
			{
				this.ComplexFields[nIndex].SetFieldCode(false);
				break;
			}
		}
	}
	else if (oFieldChar.IsEnd())
	{
		for (var nIndex = 0, nCount = this.ComplexFields.length; nIndex < nCount; ++nIndex)
		{
			if (oComplexField === this.ComplexFields[nIndex].ComplexField)
			{
				this.ComplexFields.splice(nIndex, 1);
				break;
			}
		}
	}
};
CParagraphRecalculateStateInfo.prototype.isComplexField = function()
{
	return (this.ComplexFields.length > 0 ? true : false);
};
CParagraphRecalculateStateInfo.prototype.isComplexFieldCode = function()
{
	if (!this.isComplexField())
		return false;

	for (var nIndex = 0, nCount = this.ComplexFields.length; nIndex < nCount; ++nIndex)
	{
		if (this.ComplexFields[nIndex].IsFieldCode())
			return true;
	}

	return false;
};
CParagraphRecalculateStateInfo.prototype.isHiddenComplexFieldPart = function()
{
	for (let fieldIndex = 0, fieldCount = this.ComplexFields.length; fieldIndex < fieldCount; ++ fieldIndex)
	{
		let isFieldCode = this.ComplexFields[fieldIndex].IsFieldCode();
		let isShowCode  = this.ComplexFields[fieldIndex].IsShowFieldCode();
		if (isFieldCode !== isShowCode)
			return true;
	}
	
	return false;
};
CParagraphRecalculateStateInfo.prototype.processFieldCharAndCollectComplexField = function(oChar)
{
	if (oChar.IsBegin())
	{
		var oComplexField = oChar.GetComplexField();
		if (!oComplexField)
		{
			oChar.SetUse(false);
		}
		else
		{
			oChar.SetUse(true);
			oComplexField.SetBeginChar(oChar);
			this.ComplexFields.push(new CComplexFieldStatePos(oComplexField, true));
		}
	}
	else if (oChar.IsEnd())
	{
		if (this.ComplexFields.length > 0)
		{
			oChar.SetUse(true);
			var oComplexField = this.ComplexFields[this.ComplexFields.length - 1].ComplexField;
			oComplexField.SetEndChar(oChar);
			this.ComplexFields.splice(this.ComplexFields.length - 1, 1);

			if (this.ComplexFields.length > 0 && this.ComplexFields[this.ComplexFields.length - 1].IsFieldCode())
				this.ComplexFields[this.ComplexFields.length - 1].ComplexField.SetInstructionCF(oComplexField);
		}
		else
		{
			oChar.SetUse(false);
		}
	}
	else if (oChar.IsSeparate())
	{
		if (this.ComplexFields.length > 0)
		{
			oChar.SetUse(true);
			var oComplexField = this.ComplexFields[this.ComplexFields.length - 1].ComplexField;
			oComplexField.SetSeparateChar(oChar);
			this.ComplexFields[this.ComplexFields.length - 1].SetFieldCode(false);
		}
		else
		{
			oChar.SetUse(false);
		}
	}
};
CParagraphRecalculateStateInfo.prototype.processInstruction = function(oInstruction)
{
	if (this.ComplexFields.length <= 0)
		return;

	var oComplexField = this.ComplexFields[this.ComplexFields.length - 1].ComplexField;
	if (oComplexField && null === oComplexField.GetSeparateChar())
		oComplexField.SetInstruction(oInstruction);
};

const g_PRSI = new CParagraphRecalculateStateInfo();

function CParagraphRecalculateObject()
{
    this.X      = 0;
    this.Y      = 0;
    this.XLimit = 0;
    this.YLimit = 0;

    this.Pages   = [];
    this.Lines   = [];
    this.Content = [];
}

CParagraphRecalculateObject.prototype =
{
    Save : function(Para)
    {
        this.X      = Para.X;
        this.Y      = Para.Y;
        this.XLimit = Para.XLimit;
        this.YLimit = Para.YLimit;

        this.Pages  = Para.Pages;
        this.Lines  = Para.Lines;

        var Content = Para.Content;
        var Count = Content.length;
        for ( var Index = 0; Index < Count; Index++ )
        {
            this.Content[Index] = Content[Index].SaveRecalculateObject();
        }
    },

    Load : function(Para)
    {
        Para.X      = this.X;
        Para.Y      = this.Y;
        Para.XLimit = this.XLimit;
        Para.YLimit = this.YLimit;

        Para.Pages = this.Pages;
        Para.Lines = this.Lines;

        var Count = Para.Content.length;
        for ( var Index = 0; Index < Count; Index++ )
        {
            Para.Content[Index].LoadRecalculateObject(this.Content[Index], Para);
        }
    },

    Get_DrawingFlowPos : function(FlowPos)
    {
        var Count = this.Content.length;
        for ( var Index = 0; Index < Count; Index++ )
        {
            this.Content[Index].Get_DrawingFlowPos( FlowPos );
        }
    }
};
