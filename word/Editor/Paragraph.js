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

// TODO: We need to get rid of ParaEnd inside ParaRun, and keep ParaEnd itself the same way as ParaNumbering, as a parameter
//       inside the Paragraph class itself

// TODO: Get rid of the functions Internal_GetStartPos, Internal_GetEndPos, Clear_CollaborativeMarks

// Import
var c_oAscLineDrawingRule = AscCommon.c_oAscLineDrawingRule;
var align_Right = AscCommon.align_Right;
var align_Left = AscCommon.align_Left;
var align_Center = AscCommon.align_Center;
var g_oTableId = AscCommon.g_oTableId;
var g_oTextMeasurer = AscCommon.g_oTextMeasurer;
var c_oAscRevisionsChangeType = Asc.c_oAscRevisionsChangeType;

var linerule_Exact = Asc.linerule_Exact;
var c_oAscRelativeFromV = Asc.c_oAscRelativeFromV;

var type_Paragraph = 0x0001;

var UnknownValue  = null;

var REVIEW_COLOR = new AscCommon.CColor(255, 0, 0, 255);
var REVIEW_NUMBERING_COLOR = new AscCommon.CColor(27, 156, 171, 255);

/**
 * Paragraph class
 * @constructor
 * @extends {CDocumentContentElementBase}
 */
function Paragraph(Parent, bFromPresentation)
{
	CDocumentContentElementBase.call(this, Parent);

    this.CompiledPr =
    {
        Pr         : null,  // Compiled (final paragraph style)
        NeedRecalc : true   // Whether the compiled style needs to be recalculated
    };
    this.Pr = new CParaPr();

    // Calculated frame position (CCalculatedFrame | null)
    this.CalculatedFrame = null;

    // This TextPr will apply only to the paragraph end character
    this.TextPr = new ParaTextPr();
    this.TextPr.Parent = this;

    // Section settings
    this.SectPr = undefined; // undefined or AscWord.SectPr

    this.Bounds = new CDocumentBounds(0, 0, 0, 0);

    this.RecalcInfo = new CParaRecalcInfo();

    this.Pages = []; // Array of pages (CParaPage)
    this.Lines = []; // Array of lines (CParaLine)

	this.EndInfo = new CParagraphPageEndInfo();

    if(!(bFromPresentation === true))
    {
        this.Numbering = new ParaNumbering();
    }
    else
    {
        this.Numbering = new ParaPresentationNumbering();
    }
    this.ParaEnd   =
    {
        Line  : 0,
        Range : 0
    };

    this.CurPos    = new CParagraphCurPos();
    this.Selection = new CParagraphSelection();

    this.CorrectContentFlag = 0;

    this.LogicDocument   = null;
    this.bFromDocument   = !(true === bFromPresentation);
	
    this.ApplyToAll = false; // Special parameter used in table cells.
    // True if the cell falls into the cell selection.

    this.Lock = new AscCommon.CLock(); // Whether this paragraph is locked by another user

	// TODO: When g_oIdCounter also gets a TurnOff check, replace here
	// When there is 1 user, we do not lock the paragraph on adding, since the lock is not sent to the server in such a
	// situation, but lock on any first action with the paragraph
	if (this.bFromDocument
		&& false === AscCommon.g_oIdCounter.m_bLoad
		&& true === AscCommon.History.Is_On()
		&& AscCommon.CollaborativeEditing
		&& !AscCommon.CollaborativeEditing.Is_SingleUser())
	{
		this.Lock.Set_Type(AscCommon.c_oAscLockTypes.kLockTypeMine, false);
		AscCommon.CollaborativeEditing.Add_Unlock2(this);
	}

    this.DeleteCommentOnRemove    = true; // Whether we delete comments in the Internal_Content_Remove functions

    this.m_oContentChanges = new AscCommon.CContentChanges(); // list of changes (adding/deleting elements)

    // Properties needed for presentations
    this.PresentationPr =
    {
        Level  : 0,
        Bullet : new CPresentationBullet()
    };

    this.FontMap =
    {
        Map        : {},
        NeedRecalc : true
    };

    this.SearchResults = {};

    this.SpellChecker  = new AscWord.CParagraphSpellChecker(this);

    this.NearPosArray  = [];

    this.Content = [];
	
	// Add the "paragraph end" element to the content
	let endRun = new AscWord.CRun();
	endRun.SetParagraph(this);
	endRun.SetParent(this);
	endRun.AddToContent(0, new AscWord.CRunParagraphMark());
	this.Content[0] = endRun;

    this.StartState = null;

    this.CollPrChange = false;

	// On loading we must not generate IDs, otherwise they will differ between users
	this.ParaId = !AscCommon.g_oIdCounter.IsLoad() ? AscCommon.CreateDurableId() : undefined;
	this.TextId = undefined;

    // Add this class to the Id table (must be at the end of the constructor)
    AscCommon.g_oTableId.Add( this, this.Id );
    if(bFromPresentation === true && AscCommon.History.Is_On())
    {
        this.Save_StartState();
    }
}

Paragraph.prototype = Object.create(CDocumentContentElementBase.prototype);
Paragraph.prototype.constructor = Paragraph;

Paragraph.prototype.GetType = function()
{
	return type_Paragraph;
};
Paragraph.prototype.Save_StartState = function()
{
	this.StartState = new CParagraphStartState(this);
};
Paragraph.prototype.Use_Wrap = function()
{
	if (true !== this.Is_Inline())
		return false;

	return true;
};
Paragraph.prototype.UseLimit = function()
{
	return Asc.NoYLimit !== this.YLimit;
};
Paragraph.prototype.Set_Pr = function(oNewPr)
{
	return this.SetDirectParaPr(oNewPr);
};
Paragraph.prototype.SetParaId = function(paraId)
{
	if (this.ParaId === paraId)
		return;
	
	AscCommon.History.Add(new AscDFH.CChangesParagraphParaId(this, this.ParaId, paraId));
	this.ParaId = paraId;
};
Paragraph.prototype.GetParaId = function()
{
	return this.ParaId;
};
Paragraph.prototype.SetTextId = function(textId)
{
	if (this.TextId === textId)
		return;
	
	AscCommon.History.Add(new AscDFH.CChangesParagraphTextId(this, this.TextId, textId));
	this.TextId = textId;
};
Paragraph.prototype.GetTextId = function()
{
	return this.TextId;
};
/**
 * @param paraPr {AscWord.CParaPr}
 */
Paragraph.prototype.SetPr = function(paraPr)
{
	return this.SetDirectParaPr(paraPr);
};
/**
 * Set the direct settings of the paragraph as a whole
 * @param oParaPr {CParaPr}
 */
Paragraph.prototype.SetDirectParaPr = function(oParaPr)
{
	if (!oParaPr)
		return;

	var oNumPr = this.Pr.NumPr;

	var oNewPr = oParaPr.Copy(true);

	AscCommon.History.Add(new CChangesParagraphPr(this, this.Pr, oNewPr));

	this.Pr = oNewPr;

	this.Recalc_CompiledPr();
	this.private_UpdateTrackRevisionOnChangeParaPr(true);
	this.UpdateDocumentOutline();

	if (!oNumPr || !this.Pr.NumPr || oNumPr.NumId !== this.Pr.NumPr.NumId || oNumPr.Lvl !== this.Pr.NumPr.Lvl)
	{
		this.private_RefreshNumbering(oNumPr);
		this.private_RefreshNumbering(this.Pr.NumPr);
	}
};
/**
 * Set the direct settings for the text
 * @param oTextPr {CTextPr}
 */
Paragraph.prototype.SetDirectTextPr = function(oTextPr)
{
	// TODO: For now we go through only the top-level elements of the paragraph (without depth-first search), since this function is used
	//       only for new paragraphs

	for (var nIndex = 0, nCount = this.Content.length; nIndex < nCount; ++nIndex)
	{
		var oRun = this.Content[nIndex];
		if (oRun.Type === para_Run)
		{
			oRun.Set_Pr(oTextPr.Copy());

			// TODO: Rework ParaEnd
			if (nIndex === nCount - 1)
			{
				this.TextPr.Set_Value(oTextPr.Copy());
			}
		}
	}
};
Paragraph.prototype.Copy = function(Parent, DrawingDocument, oPr)
{
	var Para = new AscWord.Paragraph(Parent, !this.bFromDocument);

	if (!oPr)
		oPr = {};

	if (false !== oPr.CopyReviewPr)
		oPr.CopyReviewPr = true;

	oPr.Paragraph = Para;

	// Copy the settings
	Para.Set_Pr(this.Pr.Copy(true, oPr));

	if (this.LogicDocument && null !== this.LogicDocument.CopyNumberingMap && undefined !== Para.Pr.NumPr && undefined !== Para.Pr.NumPr.NumId)
	{
		var NewId = this.LogicDocument.CopyNumberingMap[Para.Pr.NumPr.NumId];
		if (undefined !== NewId)
			Para.SetNumPr(NewId, Para.Pr.NumPr.Lvl);
	}

	Para.TextPr.Set_Value(this.TextPr.Value.Copy(undefined, oPr));

	// Delete the content of the new paragraph
	Para.Internal_Content_Remove2(0, Para.Content.length);

	// Copy the content of the paragraph
	var Count = this.Content.length;
	var arrMoveMarks = [];
	for (var Index = 0; Index < Count; Index++)
	{
		var Item = this.Content[Index];

		if (para_Comment === Item.Type && (true === oPr.SkipComments || oPr.Comparison && oPr.Comparison.skipCommentElementOnCopyParagraph(Item)))
			continue;
		if (para_Bookmark === Item.Type && true === oPr.SkipBookmarks)
			continue;

		let newItems = Item.Copy(false, oPr);
		if (oPr.Comparison && oPr.CheckComparisonMoveMarks)
		{
			var bContinue = oPr.Comparison.checkCopyParagraphElement(Item, newItems, arrMoveMarks);
			if (bContinue)
			{
				continue;
			}
			else
			{
				arrMoveMarks = [];
			}
		}
		if (Array.isArray(newItems))
		{
			for (let newIndex = 0, newCount = newItems.length; newIndex < newCount; ++newIndex)
			{
				Para.Internal_Content_Add(Para.Content.length, newItems[newIndex], false);
			}
		}
		else if (newItems)
		{
			Para.Internal_Content_Add(Para.Content.length, newItems, false);
		}
	}

	// TODO: Once we rework para_End, rework here
	// Since the para_End element is not copied in the run, add it here separately

	var EndRun = new ParaRun(Para);
	EndRun.Add_ToContent(0, new AscWord.CRunParagraphMark());
	Para.Internal_Content_Add(Para.Content.length, EndRun, false);

	EndRun.Set_Pr(this.TextPr.Value.Copy(undefined, oPr));

	if (oPr && oPr.CopyReviewPr)
	{
		let reviewType = this.GetReviewType();
		let reviewInfo = this.GetReviewInfo();
		EndRun.SetReviewTypeWithInfo(reviewType, reviewInfo ? reviewInfo.Copy() : undefined, false);
	}

	if(oPr && oPr.Comparison)
	{
		oPr.Comparison.checkCopyParaRun(EndRun, this.GetParaEndRun());
	}

	// Add the section at the end
	if (undefined !== this.SectPr)
	{
		var oLogicDocument = this.SectPr.LogicDocument;
		var bCopyHdrFtr = undefined;
		if(oPr && oPr.Comparison)
		{
			oLogicDocument = oPr.Comparison.originalDocument;
			bCopyHdrFtr = true;
		}
		var SectPr = new AscWord.SectPr(oLogicDocument);
		SectPr.Copy(this.SectPr, bCopyHdrFtr, oPr);
		Para.Set_SectionPr(SectPr);
	}

	Para.RemoveSelection();
	Para.MoveCursorToStartPos(false);

	return Para;
};
Paragraph.prototype.Copy2 = function(Parent)
{
	var Para = new AscWord.Paragraph(Parent, true);

	// Copy the settings
	Para.Set_Pr(this.Pr.Copy());

	Para.TextPr.Set_Value(this.TextPr.Value.Copy());

	// Delete the content of the new paragraph
	Para.Internal_Content_Remove2(0, Para.Content.length);

	// Copy the content of the paragraph
	var Count = this.Content.length;
	for (var Index = 0; Index < Count; Index++)
	{
		var Item = this.Content[Index];
		Para.Internal_Content_Add(Para.Content.length, Item.Copy2(), false);
	}


	Para.RemoveSelection();
	Para.MoveCursorToStartPos(false);

	return Para;
};

Paragraph.prototype.createDuplicateForSmartArt = function(Parent, oPr)
{
	var Para = new AscWord.Paragraph(Parent, true);
	Para.Set_Pr(this.Pr.createDuplicateForSmartArt());
	Para.TextPr.Set_Value(this.TextPr.Value.createDuplicateForSmartArt(oPr));
	Para.Internal_Content_Remove2(0, Para.Content.length);
	var Count = this.Content.length;
	for (var Index = 0; Index < Count; Index++)
	{
		var Item = this.Content[Index];
		Para.Internal_Content_Add(Para.Content.length, Item.createDuplicateForSmartArt(oPr), false);
	}
	return Para;
};
/**
 * Get the direct text settings for the beginning of the paragraph
 * @returns {CTextPr}
 */
Paragraph.prototype.GetFirstRunPr = function()
{
	if (this.Content.length <= 0 || para_Run !== this.Content[0].Type)
		return this.TextPr.Value.Copy();

	return this.Content[0].Pr.Copy();
};
Paragraph.prototype.GetParaEndPr = function()
{
	return this.TextPr.Value.Copy();
};
Paragraph.prototype.SetParaEndPr = function(textPr)
{
	if (!textPr)
		return;
	
	this.TextPr.Set_Value(textPr.Copy());
	let endRun = this.GetParaEndRun();
	if (endRun)
		endRun.SetPr(textPr.Copy());
};
Paragraph.prototype.Get_FirstTextPr = function()
{
	if (this.Content.length <= 0 || para_Run !== this.Content[0].Type)
		return this.Get_CompiledPr2(false).TextPr;

	return this.Content[0].Get_CompiledPr();
};
Paragraph.prototype.Get_FirstTextPr2 = function()
{
	var HyperlinkPr;
	for(var i = 0; i < this.Content.length; ++i)
	{
		if(!this.Content[i].Is_Empty())
		{
			if(para_Run === this.Content[i].Type)
			{
				return this.Content[i].Get_CompiledPr();
			}
			else if(para_Hyperlink === this.Content[i].Type)
			{
                HyperlinkPr =  this.Content[i].Get_FirstTextPr2();
                if(HyperlinkPr)
				{
					return HyperlinkPr;
				}
			}
			else if(para_Math === this.Content[i].Type)
			{
				return this.Content[i].GetFirstRPrp();
			}
		}
	}
    return this.Get_CompiledPr2(false).TextPr;
};
/**
 * Get the very first run in the paragraph
 * @returns {?ParaRun}
 */
Paragraph.prototype.GetFirstRun = function()
{
	for (var nIndex = 0, nCount = this.Content.length; nIndex < nCount; ++nIndex)
	{
		var oRun = this.Content[nIndex].GetFirstRun();
		if (oRun)
			return oRun;
	}

	return null;
};
Paragraph.prototype.GetAllDrawingObjects = function(arrDrawingObjects)
{
	if (!arrDrawingObjects)
		arrDrawingObjects = [];

	for (var nPos = 0, nCount = this.Content.length; nPos < nCount; ++nPos)
	{
		var oItem = this.Content[nPos];
		if (oItem.GetAllDrawingObjects)
			oItem.GetAllDrawingObjects(arrDrawingObjects);
	}

	return arrDrawingObjects;
};
Paragraph.prototype.GetAllComments = function(List)
{
	if (undefined === List)
		List = [];

	var Len = this.Content.length;
	for (var Pos = 0; Pos < Len; Pos++)
	{
		var Item = this.Content[Pos];

		if (para_Comment === Item.Type)
			List.push({Comment : Item, Paragraph : this});
	}

	return List;
};
Paragraph.prototype.GetAllMaths = function(List)
{
	if (undefined === List)
		List = [];

	var Len = this.Content.length;
	for (var Pos = 0; Pos < Len; Pos++)
	{
		var Item = this.Content[Pos];
		if (para_Math === Item.Type)
			List.push({Math : Item, Paragraph : this});
	}

	return List;
};
Paragraph.prototype.GetAllParagraphs = function(Props, ParaArray)
{
	if (!ParaArray)
		ParaArray = [];

	var ContentLen = this.Content.length;
	var CurPos;
	var bCheckInShapes = true;
	if(Props && Props.Shapes === false)
	{
		bCheckInShapes = false;
	}
	if(bCheckInShapes)
	{
		for (CurPos = 0; CurPos < ContentLen; CurPos++)
		{
			if (this.Content[CurPos].GetAllParagraphs)
				this.Content[CurPos].GetAllParagraphs(Props, ParaArray);
		}	
	}
	if(Props && Props.DoNotAddRemoved)
	{
		if(this.GetReviewType() === reviewtype_Remove)
		{
			return ParaArray;
		}
	}
	if (!Props || true === Props.All)
	{
		ParaArray.push(this);
	}
	else if (true === Props.Numbering)
	{
		var oCurNumPr = this.GetNumPr();
		if (!oCurNumPr)
			return;

		if (Props.NumPr instanceof AscWord.NumPr)
		{
			var oNumPr = Props.NumPr;
			if (oCurNumPr.NumId === oNumPr.NumId && (oCurNumPr.Lvl === oNumPr.Lvl || undefined === oNumPr.Lvl || null === oNumPr.Lvl))
				ParaArray.push(this);
		}
		else if (Props.NumPr instanceof Array)
		{
			for (var nIndex = 0, nCount = Props.NumPr.length; nIndex < nCount; ++nIndex)
			{
				var oNumPr = Props.NumPr[nIndex];
				if (oCurNumPr.NumId === oNumPr.NumId && (oCurNumPr.Lvl === oNumPr.Lvl || undefined === oNumPr.Lvl || null === oNumPr.Lvl))
				{
					ParaArray.push(this);
					break;
				}
			}
		}
	}
	else if (true === Props.Style)
	{
		for (var nIndex = 0, nCount = Props.StylesId.length; nIndex < nCount; nIndex++)
		{
			var StyleId = Props.StylesId[nIndex];
			if (this.Pr.PStyle === StyleId)
			{
				ParaArray.push(this);
				break;
			}
		}
	}
	else if (true === Props.Selected)
	{
		if (true === this.Selection.Use)
			ParaArray.push(this);
	}

	return ParaArray;
};
Paragraph.prototype.GetAllTables = function(oProps, arrTables)
{
	if (!arrTables)
		arrTables = [];

	for (var nCurPos = 0, nLen = this.Content.length; nCurPos < nLen; ++nCurPos)
	{
		if (this.Content[nCurPos].GetAllTables)
			this.Content[nCurPos].GetAllTables(oProps, arrTables);
	}

	return arrTables;
};
Paragraph.prototype.GetAllParaMaths = function(arrParaMaths)
{
	if (!arrParaMaths)
		arrParaMaths = [];

	for (var nCurPos = 0, nLen = this.Content.length; nCurPos < nLen; ++nCurPos)
	{
		if (para_Math === this.Content[nCurPos].Type)
			arrParaMaths.push(this.Content[nCurPos]);
	}

	return arrParaMaths;
};
Paragraph.prototype.GetAllPermRangeMarks = function(marks)
{
	if (!marks)
		marks = [];
	
	for (let i = 0, count = this.Content.length; i < count; ++i)
	{
		this.Content[i].GetAllPermRangeMarks(marks);
	}
	
	return marks;
};

Paragraph.prototype.GetAllSeqFieldsByType = function(sType, aFields)
{
	var nOutlineLevel = this.GetOutlineLvl()
	if(undefined !== nOutlineLevel && null !== nOutlineLevel)
	{
		aFields.push(nOutlineLevel)
	}
	for(var i = 0; i < this.Content.length; ++i)
	{
		this.Content[i].GetAllSeqFieldsByType(sType, aFields);
	}
};

Paragraph.prototype.Get_PageBounds = function(CurPage)
{
	if (!this.Pages[CurPage])
		return new CDocumentBounds(0, 0, 0, 0);

	return this.Pages[CurPage].Bounds;
};
Paragraph.prototype.GetContentBounds = function(CurPage)
{
	var oPage = this.Pages[CurPage];
	if (!oPage || oPage.StartLine > oPage.EndLine)
		return this.Get_PageBounds(CurPage).Copy();

	var isJustify = (this.Get_CompiledPr2(false).ParaPr.Jc === AscCommon.align_Justify) && this.Lines.length > 1;

	var oBounds = null;
	for (var CurLine = oPage.StartLine; CurLine <= oPage.EndLine; ++CurLine)
	{
		var oLine = this.Lines[CurLine];

		var Top    = oLine.Top + oPage.Y;
		var Bottom = oLine.Bottom + oPage.Y;

		var Left = null, Right = null;

		for (var CurRange = 0, RangesCount = oLine.Ranges.length; CurRange < RangesCount; ++CurRange)
		{
			var oRange = oLine.Ranges[CurRange];
			if (null === Left || Left > oRange.XVisible)
				Left = oRange.XVisible;

			if (isJustify)
			{
				if (null === Right || Right < oRange.XEnd)
					Right = oRange.XEnd;
			}
			else
			{
				if (null === Right || Right < oRange.XVisible + oRange.W + oRange.WEnd + oRange.WBreak)
					Right = oRange.XVisible + oRange.W + oRange.WEnd + oRange.WBreak;
			}
		}


		if (!oBounds)
		{
			oBounds = new CDocumentBounds(Left, Top, Right, Bottom);
		}
		else
		{
			if (oBounds.Top > Top)
				oBounds.Top = Top;

			if (oBounds.Bottom < Bottom)
				oBounds.Bottom = Bottom;

			if (oBounds.Left > Left)
				oBounds.Left = Left;

			if (oBounds.Right < Right)
				oBounds.Right = Right;
		}
	}

	return oBounds;
};
Paragraph.prototype.Get_EmptyHeight = function()
{
	var Pr        = this.Get_CompiledPr();
	var EndTextPr = Pr.TextPr.Copy();
	EndTextPr.Merge(this.TextPr.Value);

	g_oTextMeasurer.SetTextPr(EndTextPr, this.Get_Theme());
	g_oTextMeasurer.SetFontSlot(AscWord.fontslot_ASCII);

	return g_oTextMeasurer.GetHeight();
};
Paragraph.prototype.Get_Theme = function()
{
	return this.GetTheme();
};
Paragraph.prototype.GetTheme = function()
{
	if (this.Parent)
		return this.Parent.Get_Theme();
	
	return AscFormat.GetDefaultTheme();
};
Paragraph.prototype.getTheme = function()
{
	return this.GetTheme();
};
Paragraph.prototype.Get_ColorMap = function()
{
	return this.GetColorMap();
};
Paragraph.prototype.GetColorMap = function()
{
	if (this.Parent)
		return this.Parent.Get_ColorMap();
	
	return AscFormat.GetDefaultColorMap();
};
Paragraph.prototype.getColorMap = function()
{
	return this.GetColorMap();
};
Paragraph.prototype.Reset = function(X, Y, XLimit, YLimit, PageNum, ColumnNum, ColumnsCount, sectionIndex, sectPr)
{
	this.X      = X;
	this.Y      = Y;
	this.XLimit = XLimit;
	this.YLimit = YLimit;

	var ColumnNumOld = this.ColumnNum;
	var PageNumOld   = this.PageNum;

	this.PageNum      = PageNum;
	this.ColumnNum    = ColumnNum ? ColumnNum : 0;
	this.ColumnsCount = ColumnsCount ? ColumnsCount : 1;
	this.SectionNum   = sectionIndex ? sectionIndex : 0;
	
	// On the first recalculation of the paragraph this.Parent.RecalcInfo.Can_RecalcObject() will always be true, but on repeated ones
	// it will not, except when the paragraph changes its location across pages and columns
	if (true === this.Parent.RecalcInfo.Can_RecalcObject() || ColumnNumOld !== this.ColumnNum || PageNumOld !== this.PageNum)
	{
		this.private_RecalculateColumnLimits();
	}
	
	this.ResetSection(X, Y, XLimit, YLimit, PageNum, sectionIndex, sectPr);
};
Paragraph.prototype.private_RecalculateColumnLimits = function()
{
	var X      = this.X;
	var Y      = this.Y;
	var XLimit = this.XLimit;
	var YLimit = this.Y;

	this.X_ColumnStart = X;
	this.X_ColumnEnd   = XLimit;

	if (this.bFromDocument && this.LogicDocument && this.LogicDocument.GetCompatibilityMode() <= AscCommon.document_compatibility_mode_Word14)
	{
		// Here it does not work quite like in MSWord version 14 and earlier. We take the first text settings and use them
		// to estimate the height of the first line. MSWord calculates the first line and takes its exact parameters.
		// Temporarily abandoned such a scheme, so as not to burden the calculation with extra actions that would have to be done
		// every time for the sake of a degenerate situation. In the overwhelming majority of cases the current variant gives the same
		// result as in Word.

		var oParaPr      = this.Get_CompiledPr2(false).ParaPr;
		var oFirstTextPr = this.Get_FirstTextPr();
		g_oTextMeasurer.SetTextPr(oFirstTextPr, this.Get_Theme());
		g_oTextMeasurer.SetFontSlot(AscWord.fontslot_ASCII);
		YLimit = Y + g_oTextMeasurer.GetHeight() + oParaPr.Spacing.Before + oParaPr.Spacing.After;

		// These values are needed for the correct calculation of picture positions, see bug #34392
		var Ranges = this.Parent.CheckRange(X, Y, XLimit, YLimit, Y, YLimit, X, XLimit, this.PageNum, true);
		if (Ranges.length > 0)
		{
			if (Math.abs(Ranges[0].X0 - X) < 0.001)
				this.X_ColumnStart = Ranges[0].X1;
			else
				this.X_ColumnStart = X;

			if (Math.abs(Ranges[Ranges.length - 1].X1 - XLimit) < 0.001)
				this.X_ColumnEnd = Ranges[Ranges.length - 1].X0;
			else
				this.X_ColumnEnd = XLimit;

			// The situation when, because of wrapping, the line moves down as a whole
			if (this.X_ColumnStart > this.X_ColumnEnd)
			{
				this.X_ColumnStart = X;
				this.X_ColumnEnd   = XLimit;
			}
		}
	}
};
/**
 * Copy the paragraph properties
 */
Paragraph.prototype.CopyPr = function(OtherParagraph)
{
	return this.CopyPr_Open(OtherParagraph);
};
/**
 * Copy the paragraph properties when opening and copying
 */
Paragraph.prototype.CopyPr_Open = function(OtherParagraph)
{
	OtherParagraph.X      = this.X;
	OtherParagraph.XLimit = this.XLimit;

	if ("undefined" != typeof(OtherParagraph.NumPr))
		OtherParagraph.RemoveNumPr();

	var NumPr = this.GetNumPr();
	if (undefined != NumPr)
	{
		OtherParagraph.SetNumPr(NumPr.NumId, NumPr.Lvl);
	}
	// Copy the direct settings of the paragraph at the end, because, for example, numbering may
	// change them.
	var oOldPr        = OtherParagraph.Pr;
	OtherParagraph.Pr = this.Pr.Copy(true);
	AscCommon.History.Add(new CChangesParagraphPr(OtherParagraph, oOldPr, OtherParagraph.Pr));
	OtherParagraph.private_UpdateTrackRevisionOnChangeParaPr(true);

	if (this.bFromDocument)
		OtherParagraph.Style_Add(this.Style_Get(), true);

	// TODO: The other paragraph is, as a rule, new, so the Apply function can be used, but actually this needs to be
	//       reworked into a proper Set_Pr function.
	OtherParagraph.TextPr.Apply_TextPr(this.TextPr.Value);
};
/**
 * Update the cursor and selection positions while adding elements
 * @param nPosition {number}
 * @param [nCount=1] {number}
 */
Paragraph.prototype.private_UpdateSelectionPosOnAdd = function(nPosition, nCount)
{
	if (this.Content.length <= 0)
	{
		this.CurPos.ContentPos  = 0;
		this.Selection.StartPos = 0;
		this.Selection.EndPos   = 0;
		return;
	}

	if (undefined === nCount || null === nCount)
		nCount = 1;

	if (this.CurPos.ContentPos >= nPosition)
		this.CurPos.ContentPos += nCount;

	if (this.Selection.StartPos >= nPosition)
		this.Selection.StartPos += nCount;

	if (this.Selection.EndPos >= nPosition)
		this.Selection.EndPos += nCount;

	this.Selection.StartPos = Math.max(0, Math.min(this.Content.length - 1, this.Selection.StartPos));
	this.Selection.EndPos   = Math.max(0, Math.min(this.Content.length - 1, this.Selection.EndPos));
	this.CurPos.ContentPos  = Math.max(0, Math.min(this.Content.length - 1, this.CurPos.ContentPos));
};
/**
 * Update the cursor and selection positions while deleting elements
 * @param nPosition {number}
 * @param nCount {number}
 */
Paragraph.prototype.private_UpdateSelectionPosOnRemove = function(nPosition, nCount)
{
	if (this.CurPos.ContentPos >= nPosition + nCount)
	{
		this.CurPos.ContentPos -= nCount;
	}
	else if (this.CurPos.ContentPos >= nPosition)
	{
		if (nPosition < this.Content.length)
			this.CurPos.ContentPos = nPosition;
		else if (nPosition > 0)
			this.CurPos.ContentPos = nPosition - 1;
		else
			this.CurPos.ContentPos = 0;
	}

	if (this.Selection.StartPos <= this.Selection.EndPos)
	{
		if (this.Selection.StartPos >= nPosition + nCount)
			this.Selection.StartPos -= nCount;
		else if (this.Selection.StartPos >= nPosition)
			this.Selection.StartPos = nPosition;

		if (this.Selection.EndPos >= nPosition + nCount)
			this.Selection.EndPos -= nCount;
		else if (this.Selection.EndPos >= nPosition)
			this.Selection.StartPos = nPosition - 1;

		if (this.Selection.StartPos > this.Selection.EndPos)
		{
			this.Selection.Use = false;
			this.Selection.StartPos = 0;
			this.Selection.EndPos   = 0;
		}
	}
	else
	{
		if (this.Selection.EndPos >= nPosition + nCount)
			this.Selection.EndPos -= nCount;
		else if (this.Selection.EndPos >= nPosition)
			this.Selection.EndPos = nPosition;

		if (this.Selection.StartPos >= nPosition + nCount)
			this.Selection.StartPos -= nCount;
		else if (this.Selection.StartPos >= nPosition)
			this.Selection.StartPos = nPosition - 1;

		if (this.Selection.EndPos > this.Selection.StartPos)
		{
			this.Selection.Use = false;
			this.Selection.StartPos = 0;
			this.Selection.EndPos   = 0;
		}
	}

	this.Selection.StartPos = Math.max(0, Math.min(this.Content.length - 1, this.Selection.StartPos));
	this.Selection.EndPos   = Math.max(0, Math.min(this.Content.length - 1, this.Selection.EndPos));
	this.CurPos.ContentPos  = Math.max(0, Math.min(this.Content.length - 1, this.CurPos.ContentPos));
};
/**
 * Add an element to the paragraph content. (Here all positions are shifted
 * CurPos.ContentPos, Selection.StartPos, Selection.EndPos)
 */
Paragraph.prototype.Internal_Content_Add = function(Pos, Item)
{
	AscCommon.History.Add(new CChangesParagraphAddItem(this, Pos, [Item]));
	this.Content.splice(Pos, 0, Item);
	this.updateTrackRevisions();
	this.private_CheckUpdateBookmarks([Item]);
	this.UpdateDocumentOutline();
	this.private_UpdateSelectionPosOnAdd(Pos, 1);

	// Update the positions in NearestPos
	var NearPosLen = this.NearPosArray.length;
	for (var Index = 0; Index < NearPosLen; Index++)
	{
		var ParaNearPos    = this.NearPosArray[Index];
		var ParaContentPos = ParaNearPos.NearPos.ContentPos;

		if (ParaContentPos.Data[0] >= Pos)
			ParaContentPos.Data[0]++;
	}

	// Update the positions in SearchResults
	for (var Id in this.SearchResults)
	{
		var ContentPos = this.SearchResults[Id].StartPos;

		if (ContentPos.Data[0] >= Pos)
			ContentPos.Data[0]++;

		ContentPos = this.SearchResults[Id].EndPos;

		if (ContentPos.Data[0] >= Pos)
			ContentPos.Data[0]++;
	}
	
	if (Item.SetParent)
		Item.SetParent(this);

	if (Item.SetParagraph)
		Item.SetParagraph(this);

	this.OnContentChange();
};
Paragraph.prototype.Add_ToContent = function(Pos, Item)
{
	this.Internal_Content_Add(Pos, Item);
};
Paragraph.prototype.AddToContentToEnd = function(Item)
{
	this.Internal_Content_Add(this.GetElementsCount(), Item);
};
Paragraph.prototype.AddToContent = function(nPos, oItem)
{
	this.Add_ToContent(nPos, oItem);
};
Paragraph.prototype.Remove_FromContent = function(Pos, Count)
{
	this.Internal_Content_Remove2(Pos, Count);
};
Paragraph.prototype.RemoveFromContent = function(nPos, nCount)
{
	return this.Internal_Content_Remove2(nPos, nCount);
};
/**
 * Add several elements to the end of the paragraph
 */
Paragraph.prototype.ConcatContent = function(arrItems)
{
	this.RemoveParaEnd();

	let nInsertPos  = this.Content.length;
	let arrNewItems = [];

	for (let nIndex = 0, nCount = arrItems.length; nIndex < nCount; ++nIndex)
	{
		let oItem = arrItems[nIndex].Copy(false, {CopyReviewPr : true});

		arrNewItems.push(oItem);
		this.Content.push(oItem);

		if (oItem.SetParent)
			oItem.SetParent(this);

		if (oItem.SetParagraph)
			oItem.SetParagraph(this);

		if (oItem.Recalc_RunsCompiledPr)
			oItem.Recalc_RunsCompiledPr();
	}

	AscCommon.History.Add(new CChangesParagraphAddItem(this, nInsertPos, arrNewItems));
	this.updateTrackRevisions();
	this.private_CheckUpdateBookmarks(arrNewItems);
	this.UpdateDocumentOutline();

	this.OnContentChange();

	this.CheckParaEnd();

	// There is no need to update the positions in NearestPos, because we add new elements to the end of the array
};
/**
 * Delete an element from the paragraph content. (Here all positions are shifted
 * CurPos.ContentPos, Selection.StartPos, Selection.EndPos)
 */
Paragraph.prototype.Internal_Content_Remove = function(Pos)
{
	var Item = this.Content[Pos];
	AscCommon.History.Add(new CChangesParagraphRemoveItem(this, Pos, [Item]));

	if (Item.PreDelete)
		Item.PreDelete();

	this.Content.splice(Pos, 1);
	this.updateTrackRevisions();
	this.private_CheckUpdateBookmarks([Item]);
	this.UpdateDocumentOutline();
	this.private_UpdateSelectionPosOnRemove(Pos, 1);

	// Update the positions in NearestPos
	var NearPosLen = this.NearPosArray.length;
	for (var Index = 0; Index < NearPosLen; Index++)
	{
		var ParaNearPos    = this.NearPosArray[Index];
		var ParaContentPos = ParaNearPos.NearPos.ContentPos;

		if (ParaContentPos.Data[0] > Pos)
			ParaContentPos.Data[0]--;
	}

	// Update the positions in SearchResults
	for (var Id in this.SearchResults)
	{
		var ContentPos = this.SearchResults[Id].StartPos;

		if (ContentPos.Data[0] > Pos)
			ContentPos.Data[0]--;

		ContentPos = this.SearchResults[Id].EndPos;

		if (ContentPos.Data[0] > Pos)
			ContentPos.Data[0]--;
	}

	// Delete the comment if necessary
	if (true === this.DeleteCommentOnRemove && para_Comment === Item.Type && this.LogicDocument)
		this.LogicDocument.RemoveComment(Item.CommentId, true, false);

	this.OnContentChange();
};
/**
 * Delete several elements
 */
Paragraph.prototype.Internal_Content_Remove2 = function(Pos, Count)
{
	if (Count <= 0)
		return;

	if (0 === Pos && this.Content.length === Count)
		return this.ClearContent();

	var CommentsToDelete = [];
	if (true === this.DeleteCommentOnRemove && this.LogicDocument && null != this.LogicDocument.Comments)
	{
		var DocumentComments = this.LogicDocument.Comments;
		for (var Index = Pos; Index < Pos + Count; Index++)
		{
			var Item = this.Content[Index];
			if (para_Comment === Item.Type)
			{
				var CommentId = Item.CommentId;
				var Comment   = DocumentComments.Get_ById(CommentId);

				if (null != Comment)
				{
					if (true === Item.Start)
						Comment.SetRangeStart(null);
					else
						Comment.SetRangeEnd(null);
				}

				CommentsToDelete.push(CommentId);
			}
		}
	}

	for (var nIndex = Pos; nIndex < Pos + Count; ++nIndex)
	{
		if (this.Content[nIndex].PreDelete)
			this.Content[nIndex].PreDelete();
	}

	var DeletedItems = this.Content.slice(Pos, Pos + Count);
	AscCommon.History.Add(new CChangesParagraphRemoveItem(this, Pos, DeletedItems));
	this.updateTrackRevisions();
	this.private_CheckUpdateBookmarks(DeletedItems);
	this.UpdateDocumentOutline();

	if (this.Selection.StartPos > Pos + Count)
		this.Selection.StartPos -= Count;
	else if (this.Selection.StartPos > Pos)
		this.Selection.StartPos = Pos;

	if (this.Selection.EndPos > Pos + Count)
		this.Selection.EndPos -= Count;
	if (this.Selection.EndPos > Pos)
		this.Selection.EndPos = Pos;

	if (this.CurPos.ContentPos > Pos + Count)
		this.CurPos.ContentPos -= Count;
	else if (this.CurPos.ContentPos > Pos)
		this.CurPos.ContentPos = Pos;

	// Update the positions in NearestPos
	var NearPosLen = this.NearPosArray.length;
	for (var Index = 0; Index < NearPosLen; Index++)
	{
		var ParaNearPos    = this.NearPosArray[Index];
		var ParaContentPos = ParaNearPos.NearPos.ContentPos;

		if (ParaContentPos.Data[0] > Pos + Count)
			ParaContentPos.Data[0] -= Count;
		else if (ParaContentPos.Data[0] > Pos)
			ParaContentPos.Data[0] = Math.max(0, Pos);
	}

	// Update the positions in SearchResults
	for (var Id in this.SearchResults)
	{
		var ContentPos = this.SearchResults[Id].StartPos;

		// TODO: The situation Pos + Count > ContentPos.Data[0] > Pos must not occur
		if (ContentPos.Data[0] > Pos + Count)
			ContentPos.Data[0] -= Count;
		else if (ContentPos.Data[0] > Pos)
			ContentPos.Data[0] = Math.max(0, Pos);

		ContentPos = this.SearchResults[Id].EndPos;

		if (ContentPos.Data[0] > Pos + Count)
			ContentPos.Data[0] -= Count;
		else if (ContentPos.Data[0] > Pos)
			ContentPos.Data[0] = Math.max(0, Pos);
	}

	this.Content.splice(Pos, Count);
	this.private_UpdateSelectionPosOnRemove(Pos, Count);

	// We delete comments afterwards, so as not to break the positions
	if(this.LogicDocument)
	{
		var CountCommentsToDelete = CommentsToDelete.length;
		for (var Index = 0; Index < CountCommentsToDelete; Index++)
		{
			this.LogicDocument.RemoveComment(CommentsToDelete[Index], true, false);
		}
	}

	this.OnContentChange();
};
/**
 * Clear the paragraph completely (including the last run)
 */
Paragraph.prototype.ClearContent = function()
{
	if (this.Content.length <= 0)
		return;

	var arrCommentsToDelete = [];
	var isDeleteComments = true === this.DeleteCommentOnRemove && null != this.LogicDocument && null != this.LogicDocument.Comments;
	var oDocumentComments = null;
	if(isDeleteComments)
	{
		oDocumentComments = this.LogicDocument.Comments;
	}
	for (var nPos = 0, nLen = this.Content.length; nPos < nLen; ++nPos)
	{
		var oItem = this.Content[nPos];

		if (isDeleteComments && para_Comment === oItem.Type)
		{
			var sCommentId = oItem.CommentId;
			var oComment   = oDocumentComments.Get_ById(sCommentId);

			if (oComment)
			{
				if (true === oItem.Start)
					oComment.SetRangeStart(null);
				else
					oComment.SetRangeEnd(null);
			}

			arrCommentsToDelete.push(sCommentId);
		}

		if (oItem.PreDelete)
			oItem.PreDelete();
	}

	AscCommon.History.Add(new CChangesParagraphRemoveItem(this, 0, this.Content));

	this.updateTrackRevisions();
	this.private_CheckUpdateBookmarks(this.Content);
	this.UpdateDocumentOutline();

	this.Selection.StartPos = 0;
	this.Selection.EndPos   = 0;
	this.CurPos.ContentPos  = 0;

	this.NearPosArray = [];

	this.Content = [];

	// We delete comments afterwards, so as not to break the positions
	if(this.LogicDocument)
	{
		for (var nIndex = 0, nCount = arrCommentsToDelete.length; nIndex < nCount; ++nIndex)
		{
			this.LogicDocument.RemoveComment(arrCommentsToDelete[nIndex], true, false);
		}
	}
};
Paragraph.prototype.OnContentChange = function()
{
	this.SpellChecker.ClearCollector();
	this.RecalcInfo.NeedSpellCheck();
	this.RecalcInfo.NeedShapeText();
	this.RecalcInfo.NeedHyphenateText();
	
	if (this.Parent && this.Parent.OnContentChange)
		this.Parent.OnContentChange();
};
Paragraph.prototype.OnTextPrChange = function()
{
	if (this.Parent && this.Parent.OnTextPrChange)
		this.Parent.OnTextPrChange();
};
Paragraph.prototype.NeedHyphenateText = function()
{
	this.RecalcInfo.NeedHyphenateText();
};
Paragraph.prototype.Clear_ContentChanges = function()
{
	this.m_oContentChanges.Clear();
};
Paragraph.prototype.Add_ContentChanges = function(Changes)
{
	this.m_oContentChanges.Add(Changes);
};
Paragraph.prototype.Refresh_ContentChanges = function()
{
	this.m_oContentChanges.Refresh();
};
/**
 * Get the current position inside the paragraph
 * @returns {CParaPos}
 */
Paragraph.prototype.GetCurrentParaPos = function(align)
{
	// First determine the line and the segment
	var ParaPos = this.Content[this.CurPos.ContentPos].GetCurrentParaPos(align);

	if (-1 !== this.CurPos.Line)
	{
		ParaPos.Line  = this.CurPos.Line;
		ParaPos.Range = this.CurPos.Range;
	}

	ParaPos.Page = this.Get_PageByLine(ParaPos.Line);

	return ParaPos;
};
/**
 * Get the line, range and page number for the specified content position
 * @param {CParagraphContentPos} contentPos
 * @param {number} [align=1] if specified position is a line break position, then it can have differents line infos
 *                           align=-1 for top-left line info
 *                           otherwise for bottom-right line info
 * @returns {CParaPos}
 */
Paragraph.prototype.getLineInfoByPos = function(contentPos, align)
{
	let state = this.SaveSelectionState();
	this.Set_ParaContentPos(contentPos, false, -1, -1, false);
	let paraPos = this.GetCurrentParaPos(align);
	this.LoadSelectionState(state);
	return paraPos;
};
Paragraph.prototype.Get_PageByLine = function(LineIndex)
{
	for (var CurPage = this.Pages.length - 1; CurPage >= 0; CurPage--)
	{
		var Page = this.Pages[CurPage];
		if (LineIndex >= Page.StartLine && LineIndex <= Page.EndLine)
			return CurPage;
	}

	return 0;
};
Paragraph.prototype.Get_ParaPosByContentPos = function(ContentPos)
{
	// First determine the line and the segment
	var ParaPos = this.Content[ContentPos.Get(0)].Get_ParaPosByContentPos(ContentPos, 1);
	var CurLine = ParaPos.Line;

	// Determine the page
	var PagesCount = this.Pages.length;
	for (var CurPage = PagesCount - 1; CurPage >= 0; CurPage--)
	{
		var Page = this.Pages[CurPage];
		if (CurLine >= Page.StartLine && CurLine <= Page.EndLine)
		{
			ParaPos.Page = CurPage;
			return ParaPos;
		}
	}

	return ParaPos;
};
/**
 * Function for converting a position inside the paragraph into a special position used in ApiRange
 * @param {AscWord.CParagraphContentPos} contentPos
 * @return {number}
 */
Paragraph.prototype.GetFlatPos = function(contentPos)
{
	// ApiRange converts the position back with the same walk over the runs, equations included
	let rangePos   = 0;
	let isFirstRun = true;
	this.CheckRunContent(function(run, startPos, endPos)
	{
		if (!isFirstRun)
			rangePos++;
		
		isFirstRun = false;
		rangePos += endPos;
	}, null, contentPos);
	
	return rangePos;
};
Paragraph.prototype.Check_Range_OnlyMath = function(CurRange, CurLine)
{
	var StartPos = this.Lines[CurLine].Ranges[CurRange].StartPos;
	var EndPos   = this.Lines[CurLine].Ranges[CurRange].EndPos;
	var Checker  = new CParagraphMathRangeChecker();

	for (var Pos = StartPos; Pos <= EndPos; Pos++)
	{
		this.Content[Pos].Check_Range_OnlyMath(Checker, CurRange, CurLine);

		if (false === Checker.Result)
			break;
	}

	if (true !== Checker.Result || null === Checker.Math || true === Checker.Math.Get_Inline())
		return null;

	return Checker.Math;
};
/**
 * Check whether the element at the given position is a non-inline formula
 * @param {number} nMathPos
 * @return {boolean}
 */
Paragraph.prototype.CheckMathPara = function(nMathPos)
{
	if (!this.Content[nMathPos] || (para_Math !== this.Content[nMathPos].Type && para_InlineLevelSdt !== this.Content[nMathPos].Type))
		return false;

	return this.CheckNotInlineObject(nMathPos);
};
/**
 * Check whether the object at the given position is non-inline
 * @param {number} nMathPos
 * @param {number | undefined} nDirection the direction in which to check, if not set, then we check in both
 * @return {boolean}
 */
Paragraph.prototype.CheckNotInlineObject = function(nMathPos, nDirection)
{
	var oChecker = new CParagraphMathParaChecker();
	if (undefined === nDirection || -1 === nDirection)
	{
		oChecker.SetDirection(-1);
		for (var nCurPos = nMathPos - 1; nCurPos >= 0; --nCurPos)
		{
			this.Content[nCurPos].ProcessNotInlineObjectCheck(oChecker);
			if (oChecker.IsStop())
				break;
		}

		// Numbering attached to a formula makes it inline.
		if (!oChecker.IsStop())
		{
			if (this.bFromDocument)
			{
				if (undefined !== this.GetNumPr())
				{
					return false;
				}
			}
			else
			{
				let oBullet = this.Get_CompiledPr2(false).ParaPr.Bullet;
				if (oBullet && !oBullet.isNone())
					return false;
			}
		}

		if (!oChecker.GetResult())
			return false;
	}

	if (undefined === nDirection || 1 === nDirection)
	{
		oChecker.SetDirection(1);
		for (var nCurPos = nMathPos + 1, nCount = this.Content.length; nCurPos < nCount; ++nCurPos)
		{
			this.Content[nCurPos].ProcessNotInlineObjectCheck(oChecker);
			if (oChecker.IsStop())
				break;
		}

		if (!oChecker.GetResult())
			return false;
	}

	return true;
};
Paragraph.prototype.RecalculateEndInfo = function(isFast, isForce)
{
	let logicDocument = this.GetLogicDocument();
	if (!logicDocument || !logicDocument.GetRecalcId)
		return;
	
	let recalcId = logicDocument.GetRecalcId();
	if (this.EndInfo.CheckRecalcId(recalcId))
		return;
	
	let prevEndInfo = this.Parent.GetPrevElementEndInfo(this);
	if (!isForce && prevEndInfo && !prevEndInfo.CheckRecalcId(recalcId))
		return;
	
	let prsi = AscWord.ParagraphStatePool.getEndInfoState();
	prsi.Reset(prevEndInfo);
	prsi.setFast(!!isFast);
	
	for (let pos = 0, count = this.Content.length; pos < count; ++pos)
	{
		this.Content[pos].RecalculateEndInfo(prsi);
	}
	
	this.EndInfo.SetFromPRSI(prsi);
	this.EndInfo.SetRecalcId(recalcId);
	
	AscWord.ParagraphStatePool.release(prsi);
};
/**
 * This function is called when no changes have happened to this element or to the elements before it and we
 * just update EndInfo.RecalcId
 */
Paragraph.prototype.UpdateEndInfoRecalcId = function()
{
	let logicDocument = this.GetLogicDocument();
	if (!logicDocument || !logicDocument.GetRecalcId)
		return;
	
	this.EndInfo.SetRecalcId(logicDocument.GetRecalcId());
};
Paragraph.prototype.GetEndInfo = function()
{
	return this.EndInfo;
};
Paragraph.prototype.GetEndInfoByPage = function(CurPage)
{
	// A negative value may come here
	if (CurPage < 0)
		return this.Parent ? this.Parent.GetPrevElementEndInfo(this) : null;
	else
		return this.Pages[CurPage].EndInfo.Copy();
};
Paragraph.prototype.Recalculate_PageEndInfo = function(PRSW, CurPage)
{
	var PrevInfo = ( 0 === CurPage ? this.Parent.GetPrevElementEndInfo(this) : this.Pages[CurPage - 1].EndInfo.Copy() );

	var PRSI = AscWord.ParagraphStatePool.getEndInfoState();

	PRSI.Reset(PrevInfo);

	var StartLine  = this.Pages[CurPage].StartLine;
	var EndLine    = this.Pages[CurPage].EndLine;

	for (var CurLine = StartLine; CurLine <= EndLine; CurLine++)
	{
		var RangesCount = this.Lines[CurLine].Ranges.length;
		for (var CurRange = 0; CurRange < RangesCount; CurRange++)
		{
			var StartPos = this.Lines[CurLine].Ranges[CurRange].StartPos;
			var EndPos   = this.Lines[CurLine].Ranges[CurRange].EndPos;
			for (var CurPos = StartPos; CurPos <= EndPos; CurPos++)
			{
				this.Content[CurPos].Recalculate_PageEndInfo(PRSI, CurLine, CurRange);
			}
		}
	}

	this.Pages[CurPage].EndInfo.SetFromPRSI(PRSI);

	if (PRSW)
		this.Pages[CurPage].EndInfo.RunRecalcInfo = PRSW.RunRecalcInfoBreak;
	
	AscWord.ParagraphStatePool.release(PRSI)
};
Paragraph.prototype.UpdateEndInfo = function()
{
	for (var CurPage = 0, PagesCount = this.Pages.length; CurPage < PagesCount; CurPage++)
	{
		this.Recalculate_PageEndInfo(null, CurPage);
	}
};
Paragraph.prototype.Recalculate_Drawing_AddPageBreak = function(CurLine, CurPage, RemoveDrawings)
{
	if (true === RemoveDrawings)
	{
		// We must delete from the corresponding FlowObjects all the Flow objects that come before this place in the paragraph
		for (var TempPage = 0; TempPage <= CurPage; TempPage++)
		{
			var DrawingsLen = this.Pages[TempPage].Drawings.length;
			for (var CurPos = 0; CurPos < DrawingsLen; CurPos++)
			{
				var Item = this.Pages[TempPage].Drawings[CurPos];
				this.Parent.DrawingObjects.removeById(Item.PageNum, Item.Get_Id());
			}

			this.Pages[TempPage].Drawings = [];
		}
	}

	this.Pages[CurPage].Set_EndLine(CurLine - 1);

	if (0 === CurLine)
		this.Lines[-1] = new CParaLine(0);
};
/**
 * Check whether there are embedded PageBreaks in the paragraph
 * @return {bool}
 */
Paragraph.prototype.Check_PageBreak = function()
{
	// TODO: perhaps this check should be done while adding/deleting elements from the paragraph
	var Count = this.Content.length;
	for (var Pos = 0; Pos < Count; Pos++)
	{
		if (true === this.Content[Pos].Check_PageBreak())
			return true;
	}

	return false;
};
/**
 * Check whether the page needs to be broken after the given PageBreak element
 * @param oPageBreakItem {AscWord.CRunBreak}
 * @returns {boolean}
 */
Paragraph.prototype.CheckSplitPageOnPageBreak = function(oPageBreakItem)
{
	// We do not check the last paragraph with a page break. Word does the same.
	// We take the page/column break into account only if we are in the main part of the document, or
	// in a SdtContent nested in it (the nesting may be multilevel)
	var oParent = this.Parent;
	while (oParent instanceof CDocumentContent && oParent.IsBlockLevelSdtContent())
		oParent = oParent.GetParent().GetParent();

	if (oParent instanceof CDocument && !this.GetNextParagraph())
		return true;

	var oChecker = new CParagraphCheckSplitPageOnPageBreak(oPageBreakItem, this.GetLogicDocument());
	for (var nPos = 0, nCount = this.Content.length; nPos < nCount; ++nPos)
	{
		if (this.Content[nPos].CheckSplitPageOnPageBreak(oChecker))
			return true;
	}

	return false;
};
/**
 * Recalculate the given element position or the current cursor position.
 */
Paragraph.prototype.Internal_Recalculate_CurPos = function(updateCurPos, updateTarget, returnTarget)
{
	let transform = this.Get_ParentTextTransform();
	let result = {
		X         : 0,
		Y         : 0,
		Height    : 0,
		PageNum   : 0,
		Internal  : {
			Line  : 0,
			Page  : 0,
			Range : 0
		},
		Transform : transform
	};

	if (!this.IsRecalculated() || this.Lines.length <= 0)
		return result;

	var LinePos = this.GetCurrentParaPos();

	if (-1 === LinePos.Line || LinePos.Line >= this.Lines.length)
		return result;

	var CurLine  = LinePos.Line;
	var CurRange = LinePos.Range;
	var CurPage  = LinePos.Page;

	// If a line is explicitly specified in the current position
	if (-1 !== this.CurPos.Line)
	{
		CurLine  = this.CurPos.Line;
		CurRange = this.CurPos.Range;
	}

	if (this.Lines[CurLine].Ranges.length <= 0)
		return result;
	
	let startPos = this.Lines[CurLine].Ranges[CurRange].StartPos;
	let endPos   = this.Lines[CurLine].Ranges[CurRange].EndPos;
	
	let positionCalculator = new AscWord.ParagraphPositionCalculator(this);
	positionCalculator.reset(CurPage, CurLine, CurRange);
	for (let pos = startPos; pos <= endPos; ++pos)
	{
		let item = this.Content[pos];
		item.recalculateCursorPosition(positionCalculator, pos === this.CurPos.ContentPos);
	}
	
	let point  = positionCalculator.getXY();
	result.X = point.x;
	result.Y = point.y;
	result.PageNum = this.GetAbsolutePage(CurPage);

	result.Internal.Line  = CurLine;
	result.Internal.Page  = CurPage;
	result.Internal.Range = CurRange;
	
	if (updateCurPos)
	{
		this.CurPos.X        = point.x;
		this.CurPos.Y        = point.y;
		this.CurPos.PagesPos = CurPage;
	}
	
	let drawingDocument = this.getDrawingDocument();
	if (updateTarget && drawingDocument)
	{
		let target = positionCalculator.getTargetXY();
		
		let targetX = target.x;
		let targetY = target.y;
		let targetH = target.h;
		let ascent  = target.ascent;
		
		let color = positionCalculator.getTargetColor();
		
		// Special hack for scrolling to the last selected line
		let logicDocument = this.GetLogicDocument();
		if (logicDocument
			&& logicDocument.IsDocumentEditor()
			&& !logicDocument.IsStartSelection()
			&& this.IsSelectionUse())
		{
			let paraLine = this.Lines[CurLine];
			let paraPage = this.Pages[CurPage];
			
			if (paraLine && paraPage)
			{
				targetY = paraPage.Y + paraLine.Top;
				targetH = paraLine.Bottom - paraLine.Top;
				ascent  = paraLine.Metrics.Ascent;
			}
		}
		
		
		let absPage = this.GetAbsolutePage(CurPage);
		let pdfForm = this.Parent && this.Parent.ParentPDF ? this.Parent.ParentPDF : null;
		
		// TODO: Remove this stub
		// stub for updating target (the cursor)
		// since for any form the CDocumentContent object has page == 0
		if (pdfForm)
			absPage = pdfForm.GetPage();
		
		if (this.GetFramePr())
		{
			let lineTop = this.Pages[CurPage].Y + this.Lines[CurLine].Top;
			let lineBot = this.Pages[CurPage].Y + this.Lines[CurLine].Bottom;
			
			let top = Math.max(lineTop, targetY);
			let bot = Math.min(lineBot, targetY + targetH);
			
			targetH = bot - top;
			targetY = top;
		}
		
		if (this.Parent && this.Parent instanceof AscWord.CDocumentContent)
		{
			let relPage = this.GetRelativePage(CurPage);
			let clip = this.Parent.GetClip(relPage);
			if (clip)
			{
				let x0 = clip.correctX0(targetX);
				let x1 = clip.correctX1(targetX);
				
				let y0 = clip.correctY0(targetY);
				let y1 = clip.correctY1(targetY + targetH);
				
				if (x0 > x1 || y0 > y1)
				{
					targetH = 0;
					ascent  = 0;
				}
			}
		}
		
		drawingDocument.SetTargetColor(color.r, color.g, color.b);
		drawingDocument.SetTargetSize(targetH, ascent);
		drawingDocument.UpdateTargetTransform(transform);
		drawingDocument.UpdateTarget(targetX, targetY, absPage);
	}
	
	if (returnTarget)
	{
		let target = positionCalculator.getTargetXY();
		
		result.Y      = target.y;
		result.Height = target.h;
	}
	
	return result;
};
/**
 * Check whether the borders are empty
 */
Paragraph.prototype.Internal_Is_NullBorders = function(Borders)
{
	if (border_None != Borders.Top.Value || border_None != Borders.Bottom.Value ||
		border_None != Borders.Left.Value || border_None != Borders.Right.Value ||
		border_None != Borders.Between.Value)
		return false;

	return true;
};
Paragraph.prototype.IsSingleRangeOnLine = function(nCurLine, nCurRange)
{
	let arrRanges    = this.Lines[nCurLine].Ranges;
	let nRangesCount = arrRanges.length;

	if (nRangesCount <= 1)
		return true;

	if (2 === nRangesCount)
	{
		return ((0 === nCurRange && !arrRanges[0].IsZeroRange() && arrRanges[1].IsZeroRange())
			|| (1 === nCurRange && arrRanges[0].IsZeroRange() && !arrRanges[1].IsZeroRange()))
	}
	else if (3 === nRangesCount)
	{
		return (1 === nCurRange
			&& arrRanges[0].IsZeroRange()
			&& !arrRanges[1].IsZeroRange()
			&& arrRanges[2].IsZeroRange());
	}

	return false;
};
/**
 * Get the current text settings of the numbering
 * @returns {CTextPr}
 */
Paragraph.prototype.GetNumberingTextPr = function()
{
	let numTextPr = this.Get_CompiledPr2(false).TextPr.Copy();
	
	// Word does not draw an underline on the list symbol if it came from the paragraph mark settings
	let _underline = numTextPr.Underline;

	let paraMarkTextPr = this.TextPr.Value;
	if (paraMarkTextPr.RStyle)
	{
		let styleManager = this.Parent.GetStyles();
		let styleTextPr  = styleManager.Get_Pr(paraMarkTextPr.RStyle, styletype_Character).TextPr;
		numTextPr.Merge(styleTextPr);
	}

	numTextPr.Merge(paraMarkTextPr);
	numTextPr.Underline = _underline;
	
	let numbering = this.Parent.GetNumbering();
	
	let numPr = this.GetNumPr();
	if (!numPr)
		numPr = this.GetPrChangeNumPr();
	
	let num = numPr ? numbering.GetNum(numPr.NumId) : null;
	if (!num)
		return numTextPr;
	
	let numLvl = num.GetLvl(numPr.Lvl);
	numTextPr.Merge(numLvl.GetTextPr());

	// TODO: For now we always return the font lying in Ascii, in the future this will need to be reworked
	if (undefined !== numTextPr.RFonts && null !== numTextPr.RFonts)
	{
		numTextPr.ReplaceThemeFonts(this.GetTheme().themeElements.fontScheme);

		if (!numTextPr.FontFamily)
			numTextPr.FontFamily = {Name : "", Index : -1};

		numTextPr.FontFamily.Name  = numTextPr.RFonts.Ascii.Name;
		numTextPr.FontFamily.Index = numTextPr.RFonts.Ascii.Index;
	}

	return numTextPr;
};
/**
 * Get the calculated numbering value for this paragraph
 * @returns {string}
 */
Paragraph.prototype.GetNumberingText = function(bWithoutLvlText)
{
	var oParent = this.GetParent();
	var oNumPr  = this.GetNumPr();
	
	// On copying the parent class is sometimes set incorrectly, so we check not only for the presence of
	// the parent class but also that this paragraph is present in it
	if (!oNumPr || !oParent || -1 === this.GetIndex())
		return "";

	var oNumbering = oParent.GetNumbering();
	var oNumInfo   = oParent.CalculateNumberingValues(this, oNumPr);
	return oNumbering.GetText(oNumPr.NumId, oNumPr.Lvl, oNumInfo, bWithoutLvlText, this.GetNumberingTextPr().Lang);
};
/**
 * Get the calculated numbering value for this paragraph together with the suffix
 * @returns {string}
 */
Paragraph.prototype.GetNumberingTextWithSuffix = function(pr)
{
	let numText = this.GetNumberingText(false);
	if (!numText)
		return "";
	
	let parent = this.GetParent();
	let numPr  = this.GetNumPr();
	
	let suff = parent.GetNumbering().GetNum(numPr.NumId).GetLvl(numPr.Lvl).GetSuff();
	if (Asc.c_oAscNumberingSuff.Tab === suff)
		numText += pr && undefined !== pr.TabSymbol ? pr.TabSymbol : "\t";
	else if (Asc.c_oAscNumberingSuff.Space === suff)
		numText += " ";
	
	return numText;
};
/**
 * Whether the paragraph has numbered numbering
 * @returns {boolean}
 */
Paragraph.prototype.IsNumberedNumbering = function()
{
	var oNumPr = this.GetNumPr();
	if (!oNumPr)
		return false;

	var oNumbering = this.Parent.GetNumbering();
	var oNum       = oNumbering.GetNum(oNumPr.NumId);
	if (!oNum)
		return false;

	var oLvl = oNum.GetLvl(oNumPr.Lvl);

	return oLvl.IsNumbered();
};
/**
 * Whether the paragraph has bulleted numbering
 * @returns {boolean}
 */
Paragraph.prototype.IsBulletedNumbering = function()
{
	var oNumPr = this.GetNumPr();
	if (!oNumPr)
		return false;

	var oNumbering = this.Parent.GetNumbering();
	var oNum       = oNumbering.GetNum(oNumPr.NumId);
	if (!oNum)
		return false;

	var oLvl = oNum.GetLvl(oNumPr.Lvl);

	return oLvl.IsBulleted();
};
/**
 * Whether the given segment is empty
 * @param nCurLine {number}
 * @param nCurRange {number}
 * @returns {boolean}
 */
Paragraph.prototype.IsEmptyRange = function(nCurLine, nCurRange)
{
	var Line  = this.Lines[nCurLine];
	var Range = Line.Ranges[nCurRange];

	var StartPos = Range.StartPos;
	var EndPos   = Range.EndPos;

	for (var CurPos = StartPos; CurPos <= EndPos; CurPos++)
	{
		if (false === this.Content[CurPos].IsEmptyRange(nCurLine, nCurRange))
			return false;
	}

	return true;
};
Paragraph.prototype.getLineCount = function()
{
	return this.GetLinesCount();
};
Paragraph.prototype.getLine = function(line)
{
	return this.Lines[line] ? this.Lines[line] : null;
};
Paragraph.prototype.GetLinesCount = function()
{
	if (!this.IsRecalculated())
		return 0;

	return this.Lines.length;
};
Paragraph.prototype.GetLineBounds = function(nCurLine)
{
	var oLine    = this.Lines[nCurLine];
	var nCurPage = this.getPageByLine(nCurLine);
	var oPage    = this.Pages[nCurPage];
	if (!this.IsRecalculated() || !oLine || oLine.Ranges.length <= 0 || !oPage)
		return new CDocumentBounds(0, 0, 0, 0);

	var nTop    = oPage.Y + oLine.Top;
	var nBottom = oPage.Y + oLine.Bottom;

	return new CDocumentBounds(oPage.X, nTop, oPage.XLimit, nBottom);
};
Paragraph.prototype.getLineMetrics = function(iLine)
{
	return this.Lines[iLine] ? this.Lines[iLine].Metrics : new CParaLineMetrics();
};
Paragraph.prototype.GetTextOnLine = function(nCurLine)
{
	if (!this.IsRecalculated() || this.GetLinesCount() <= nCurLine)
		return "";

	let oLine =  this.Lines[nCurLine];

	let oState = this.SaveSelectionState();

	let oStartPos = this.Get_StartRangePos2(nCurLine, 0);
	let oEndPos   = this.Get_EndRangePos2(nCurLine, oLine.Ranges.length - 1);

	this.Selection.Use = true;
	this.SetSelectionContentPos(oStartPos, oEndPos);

	this.Selection.Use   = true;
	this.Selection.Start = false;
	this.SetSelectionContentPos(oStartPos, oEndPos);
	let sResult = this.GetSelectedText(false, {
		Numbering : false,
		ParaSeparator : "",
		TableCellSeparator : "",
		TableRowSeparator : ""
	});

	this.LoadSelectionState(oState);

	return sResult;
};
/**
 * Get the text on the given line; if the line is not set, then get the text on the current line
 * @param {number} line
 */
Paragraph.prototype.getTextOnLine = function(line)
{
	if (undefined === line || -1 === line)
	{
		let posInfo = this.RecalculateCurPos();
		line = posInfo.Internal.Line;
	}
	
	return this.GetTextOnLine(line);
};
/**
 * @param {number} line
 * @return {number}
 */
Paragraph.prototype.getRangeCount = function(line)
{
	return this.Lines[line] ? this.Lines[line].Ranges.length : 0;
};
Paragraph.prototype.getRange = function(line, range)
{
	return this.Lines[line] && this.Lines[line].Ranges[range] ? this.Lines[line].Ranges[range] : null;
};
Paragraph.prototype.getTextInLineRange = function(line, range)
{
	if (!this.IsRecalculated() || !this.Lines[line] || !this.Lines[line].Ranges[range])
		return "";
	
	let paraState = this.SaveSelectionState();
	
	let startPos = this.Get_StartRangePos2(line, range);
	let endPos   = this.Get_EndRangePos2(line, range);
	
	this.Selection.Use   = true;
	this.Selection.Start = false;
	this.SetSelectionContentPos(startPos, endPos);
	
	let result = this.GetSelectedText(false, {Numbering : false});
	this.LoadSelectionState(paraState);
	return result;
};
Paragraph.prototype.Reset_RecalculateCache = function()
{

};
Paragraph.prototype.RecalculateCurPos = function(bUpdateX, bUpdateY, isUpdateTarget, isReturnTarget)
{
	if (undefined === isUpdateTarget)
		isUpdateTarget = true;
	if (undefined === isReturnTarget)
		isReturnTarget = false;

	var oCurPosInfo = this.Internal_Recalculate_CurPos(true, isUpdateTarget, isReturnTarget);

	if (bUpdateX)
		this.CurPos.RealX = oCurPosInfo.X;

	if (bUpdateY)
		this.CurPos.RealY = oCurPosInfo.Y;

	return oCurPosInfo;
};
Paragraph.prototype.GetStartPosXY = function()
{
	if (!this.IsRecalculated())
		return null;
	
	let curPos = this.Get_StartPos();
	if (!curPos)
		return null;
	
	let state = this.SaveSelectionState();
	this.Set_ParaContentPos(curPos, false, -1, -1, true); // Be sure to correct the position
	let result = this.GetCalculatedCurPosXY();
	this.LoadSelectionState(state);
	return result;
};
Paragraph.prototype.GetCalculatedCurPosXY = function()
{
	return this.Internal_Recalculate_CurPos(false, false, true);
};
Paragraph.prototype.RecalculateMinMaxContentWidth = function(isRotated)
{
	var MinMax = new CParagraphMinMaxContentWidth();

	var Count = this.Content.length;
	for (var Pos = 0; Pos < Count; Pos++)
	{
		var Item = this.Content[Pos];

		Item.SetParagraph(this);
		Item.RecalculateMinMaxContentWidth(MinMax);
	}

	var ParaPr = this.Get_CompiledPr2(false).ParaPr;
	var MinInd = ParaPr.Ind.Left + ParaPr.Ind.Right;

	if (this.bFromDocument && this.LogicDocument && this.LogicDocument.GetCompatibilityMode() >= AscCommon.document_compatibility_mode_Word15)
		MinInd += ParaPr.Ind.FirstLine;

	if (MinMax.nMinWidth > 0.001 || MinMax.nMaxWidth > 0.001)
	{
		MinMax.nMinWidth += MinInd;
		MinMax.nMaxWidth += MinInd;
	}

	if (true === isRotated)
	{
		ParaPr = this.Get_CompiledPr().ParaPr;

		// The last empty paragraph is not counted
		if (null === this.Get_DocumentNext() && true === this.Is_Empty())
			return {Min : 0, Max : 0};

		var Min = MinMax.nMaxHeight + ParaPr.Spacing.Before + ParaPr.Spacing.After;
		return {Min : Min, Max : Min};
	}

	// add 0.001 to get rid of error margins
	return {
		Min : ( MinMax.nMinWidth > 0 ? MinMax.nMinWidth + 0.001 : 0 ),
		Max : ( MinMax.nMaxWidth > 0 ? MinMax.nMaxWidth + 0.001 : 0 )
	};
};
Paragraph.prototype.Draw = function(CurPage, pGraphics)
{
	if (!this.Pages[CurPage] || this.Pages[CurPage].EndLine < 0)
		return;
	
	pGraphics.Start_Command(AscFormat.DRAW_COMMAND_PARAGRAPH, this);

	var Pr = this.Get_CompiledPr();
	let drawState = AscWord.ParagraphStatePool.getDrawState();
	drawState.init(this, pGraphics);

	// Drawing part 1:
	//    Draw a sign to the left of the paragraph if this paragraph is locked by another user
	this.Internal_Draw_1(CurPage, pGraphics, Pr);

	// Drawing part 2:
	//    Add a special symbol to the left of the paragraph, for paragraphs that have at least
	//    one of the settings: keep lines together (KeepLines), keep with next (KeepNext),
	//    page break before (PageBreakBefore)
	this.Internal_Draw_2(CurPage, pGraphics, Pr);

	// Drawing part 3:
	//    Draw the paragraph fill and various text highlights (highlight, search, co-editing).
	//    In addition, draw the side lines of the paragraph border.
	this.drawRunHighlight(CurPage, pGraphics, Pr, drawState);

	// Drawing part 4:
	//    Draw the paragraph elements themselves
	this.drawRunContentElements(CurPage, pGraphics, drawState);

	// Drawing part 5:
	//    Draw various underlines and strikethroughs.
	this.drawRunContentLines(CurPage, pGraphics, drawState);

	// Drawing part 6:
	//    Draw the top, bottom and intermediate borders
	this.Internal_Draw_6(CurPage, pGraphics, Pr);
	
	pGraphics.End_Command();
	
	AscWord.ParagraphStatePool.release(drawState);
};
Paragraph.prototype.Internal_Draw_1 = function(CurPage, pGraphics, Pr)
{
	if (this.bFromDocument && pGraphics.isSupportEditFeatures())
	{
		// If this paragraph is locked by another user, draw the corresponding sign
		if (AscCommon.c_oAscLockTypes.kLockTypeNone != this.Lock.Get_Type() && this.LogicDocument && !this.LogicDocument.IsViewModeInReview())
		{
			if (( CurPage > 0 || false === this.IsStartFromNewPage() || null === this.Get_DocumentPrev() ))
			{
				var X_min    = -1 + Math.min(this.Pages[CurPage].X, this.Pages[CurPage].X + Pr.ParaPr.Ind.Left, this.Pages[CurPage].X + Pr.ParaPr.Ind.Left + Pr.ParaPr.Ind.FirstLine);
				var Y_top    = this.Pages[CurPage].Bounds.Top;
				var Y_bottom = this.Pages[CurPage].Bounds.Bottom;

				if (true === editor.isCoMarksDraw || AscCommon.c_oAscLockTypes.kLockTypeMine != this.Lock.Get_Type())
					pGraphics.DrawLockParagraph(this.Lock.Get_Type(), X_min, Y_top, Y_bottom);
			}
		}

		// If this paragraph was changed by another user, then draw a sign
		var oColor = this.private_GetCollPrChange();
		if (false !== oColor)
		{
			if (( CurPage > 0 || false === this.IsStartFromNewPage() || null === this.Get_DocumentPrev() ))
			{
				var X_min    = -3 + Math.min(this.Pages[CurPage].X, this.Pages[CurPage].X + Pr.ParaPr.Ind.Left, this.Pages[CurPage].X + Pr.ParaPr.Ind.Left + Pr.ParaPr.Ind.FirstLine);
				var Y_top    = this.Pages[CurPage].Bounds.Top;
				var Y_bottom = this.Pages[CurPage].Bounds.Bottom;

				pGraphics.p_color(oColor.r, oColor.g, oColor.b, 255);
				pGraphics.drawVerLine(0, X_min, Y_top, Y_bottom, 0);
			}
		}

		// If this paragraph was changed in track changes mode, then draw a special sign
		if (true === this.Pr.HavePrChange())
		{
			if (( CurPage > 0 || false === this.IsStartFromNewPage() || null === this.Get_DocumentPrev() ))
			{
				var X_min    = -3 + Math.min(this.Pages[CurPage].X, this.Pages[CurPage].X + Pr.ParaPr.Ind.Left, this.Pages[CurPage].X + Pr.ParaPr.Ind.Left + Pr.ParaPr.Ind.FirstLine);
				var Y_top    = this.Pages[CurPage].Bounds.Top;
				var Y_bottom = this.Pages[CurPage].Bounds.Bottom;

				var ReviewColor = this.GetPrReviewColor();
				pGraphics.p_color(ReviewColor.r, ReviewColor.g, ReviewColor.b, 255);
				pGraphics.drawVerLine(0, X_min, Y_top, Y_bottom, 0);
			}
		}
	}
};
Paragraph.prototype.Internal_Draw_2 = function(CurPage, pGraphics, Pr)
{
	var isFirstPage = this.Check_FirstPage(CurPage);
	if (this.bFromDocument && !pGraphics.Start_Command && true === editor.ShowParaMarks && true === isFirstPage && ( true === Pr.ParaPr.KeepNext || true === Pr.ParaPr.KeepLines || true === Pr.ParaPr.PageBreakBefore ))
	{
		var SpecFont = {FontFamily : {Name : "Arial", Index : -1}, FontSize : 12, Italic : false, Bold : false};
		var SpecSym  = String.fromCharCode(0x25AA);
		pGraphics.SetFont(SpecFont);
		pGraphics.b_color1(0, 0, 0, 255);

		var CurLine  = this.Pages[CurPage].FirstLine;
		var CurRange = 0;
		var X        = this.Lines[CurLine].Ranges[CurRange].XVisible;
		var Y        = this.Pages[CurPage].Y + this.Lines[CurLine].Y;

		var SpecW = 2.5; // 2.5 mm
		var SpecX = Math.min(X, this.Pages[CurPage].X) - SpecW;

		pGraphics.FillText(SpecX, Y, SpecSym);
	}
};
Paragraph.prototype.drawRunHighlight = function(CurPage, pGraphics, Pr, drawState)
{
	var LogicDocument = this.LogicDocument;

	var bDrawBorders = this.Is_NeedDrawBorders();
	if (true === bDrawBorders && 0 === CurPage && true === this.private_IsEmptyPageWithBreak(CurPage))
		bDrawBorders = false;

	let PDSH = drawState.getHighlightState();

	var _Page = this.Pages[CurPage];

	var DocumentComments = LogicDocument && LogicDocument.Comments;
	var Page_abs         = this.GetAbsolutePage(CurPage);

	var SdtHighlightColor  = LogicDocument && this.LogicDocument.GetSdtGlobalShowHighlight && this.LogicDocument.GetSdtGlobalShowHighlight() ? this.LogicDocument.GetSdtGlobalColor() : null;
	var FormsHighlight     = LogicDocument && this.LogicDocument.GetSpecialFormsHighlight && this.LogicDocument.GetSpecialFormsHighlight() ? this.LogicDocument.GetSpecialFormsHighlight() : null;

	if (!LogicDocument || false === this.LogicDocument.ForceDrawFormHighlight
		|| (true !== this.LogicDocument.ForceDrawFormHighlight && pGraphics.isPdf()))
	{
		SdtHighlightColor = null;
		FormsHighlight    = null;
	}
	
	let isAllRolesFilled = (LogicDocument
		&& LogicDocument.IsDocumentEditor()
		&& LogicDocument.GetOFormDocument()
		&& LogicDocument.GetOFormDocument().isAllRolesFilled());

	if (FormsHighlight && FormsHighlight.IsAuto())
		FormsHighlight = null;

	PDSH.resetPage(CurPage);

	var StartLine = _Page.StartLine;
	var EndLine   = _Page.EndLine;

	//------------------------------------------------------------------------------------------------------------------
	// Draw the highlight of Fixed forms. We draw it separately, since the fill is done for the outer form
	//------------------------------------------------------------------------------------------------------------------

	// TODO: Right now the Draw_HighLights function is used here, although we need to go through and find all fixed forms
	let fixedForms = [];
	PDSH.SetCollectFixedForms(true);
	for (let curLine = StartLine; curLine <= EndLine; ++curLine)
	{
		let line        = this.Lines[curLine];
		let lineMetrics = line.Metrics;

		let Y0 = (_Page.Y + line.Y - lineMetrics.Ascent);
		let Y1 = (_Page.Y + line.Y + lineMetrics.Descent);
		if (lineMetrics.LineGap < 0)
			Y1 += lineMetrics.LineGap;
		
		PDSH.resetLine(curLine, Y0, Y1);

		for (let curRange = 0, rangesCount = line.Ranges.length; curRange < rangesCount; ++curRange)
		{
			let range = line.Ranges[curRange];
			
			PDSH.beginRange(curRange, range.XVisible, range.Spaces)

			for (let contentPos = range.StartPos; contentPos <= range.EndPos; ++contentPos)
			{
				this.Content[contentPos].Draw_HighLights(PDSH);
			}
		
			PDSH.endRange();

			var isFormShd = false;
			var oInlineSdt, isForm, oFormShd;
			for (var nSdtIndex = 0, nSdtCount = PDSH.InlineSdt.length; nSdtIndex < nSdtCount; ++nSdtIndex)
			{
				oInlineSdt = PDSH.InlineSdt[nSdtIndex];
				isForm     = oInlineSdt.IsForm();
				oFormShd   = isForm ? oInlineSdt.GetFormShd() : null;

				if (oFormShd && !oFormShd.IsNil())
				{
					isFormShd = true;
					break;
				}
			}

			if (SdtHighlightColor || FormsHighlight || isFormShd)
			{
				var oSdtBounds;

				let isDrawFormHighlight = !pGraphics.isPrintMode && !isAllRolesFilled;
				if (LogicDocument && true === LogicDocument.ForceDrawFormHighlight)
					isDrawFormHighlight = true;
				else if (!LogicDocument || false === LogicDocument.ForceDrawFormHighlight)
					isDrawFormHighlight = false;

				for (var nSdtIndex = 0, nSdtCount = PDSH.InlineSdt.length; nSdtIndex < nSdtCount; ++nSdtIndex)
				{
					oInlineSdt = PDSH.InlineSdt[nSdtIndex];
					isForm     = oInlineSdt.IsForm();
					oFormShd   = isForm ? oInlineSdt.GetFormShd() : null;

					if (!isForm || !oInlineSdt.IsFixedForm() || -1 !== fixedForms.indexOf(oInlineSdt))
						continue;

					if (isForm && pGraphics.isPdf() && !pGraphics.isPrintMode)
						continue;

					if (!isDrawFormHighlight && isForm && (!oFormShd || oFormShd.IsNil()))
						continue;

					oSdtBounds = oInlineSdt.GetFixedFormBounds();

					let formHighlightColor;
					if (oFormShd && !oFormShd.IsNil())
					{
						var oFormShdColor     = oFormShd.GetSimpleColor(this.GetTheme(), this.GetColorMap());
						var oFormShdColorDark = new CDocumentColor(oFormShdColor.r * (201 / 255) | 0, oFormShdColor.g * (225 / 255) | 0, oFormShdColor.b, 255);

						if (oInlineSdt.IsCurrentComplexForm() || !isDrawFormHighlight)
						{
							pGraphics.b_color1(oFormShdColor.r, oFormShdColor.g, oFormShdColor.b, 255);
						}
						else
						{
							if ((formHighlightColor = oInlineSdt.GetFormHighlightColor(FormsHighlight)))
								pGraphics.b_color1(formHighlightColor.r, formHighlightColor.g, formHighlightColor.b, 255);
							else
								pGraphics.b_color1(oFormShdColorDark.r, oFormShdColorDark.g, oFormShdColorDark.b, 255);
						}
					}
					else if ((formHighlightColor = oInlineSdt.GetFormHighlightColor(FormsHighlight)) && !oInlineSdt.IsCurrentComplexForm())
					{
						pGraphics.b_color1(formHighlightColor.r, formHighlightColor.g, formHighlightColor.b, 255);
					}
					else
					{
						continue;
					}

					fixedForms.push(oInlineSdt);

					pGraphics.rect(oSdtBounds.X, oSdtBounds.Y, oSdtBounds.W, oSdtBounds.H);
					pGraphics.df();
				}
			}
		}
	}
	PDSH.SetCollectFixedForms(false);
	PDSH.resetPage(CurPage);

	for (var CurLine = StartLine; CurLine <= EndLine; CurLine++)
	{
		var _Line        = this.Lines[CurLine];
		var _LineMetrics = _Line.Metrics;

		var Y0 = (_Page.Y + _Line.Y - _LineMetrics.Ascent);
		var Y1 = (_Page.Y + _Line.Y + _LineMetrics.Descent);
		if (_LineMetrics.LineGap < 0)
			Y1 += _LineMetrics.LineGap;
		
		PDSH.resetLine(CurLine, Y0, Y1);

		var RangesCount = _Line.Ranges.length;
		for (var CurRange = 0; CurRange < RangesCount; CurRange++)
		{
			var _Range   = _Line.Ranges[CurRange];
			var X        = _Range.XVisible;
			var StartPos = _Range.StartPos;
			var EndPos   = _Range.EndPos;

			// First we analyze the given line: into the arrays aHigh, aColl, aFind
			// we save the start and end positions of long runs of identical settings of
			// highlight, co-editing and search respectively.

			PDSH.beginRange(CurRange, X, _Range.Spaces);
			for (var Pos = StartPos; Pos <= EndPos; Pos++)
			{
				var Item = this.Content[Pos];
				Item.Draw_HighLights(PDSH);
			}
			PDSH.endRange();

			//----------------------------------------------------------------------------------------------------------
			// Paragraph fill
			//----------------------------------------------------------------------------------------------------------
			let paraPr = Pr.ParaPr;
			var oShdColor = paraPr.Shd.IsNil() ? null : paraPr.Shd.GetSimpleColor(this.GetTheme(), this.GetColorMap());
			if ((_Range.W > 0.001 || true === this.IsEmpty() || true !== this.IsEmptyRange(CurLine, CurRange))
				&& ((this.Pages.length - 1 === CurPage) || (CurLine < this.Pages[CurPage + 1].FirstLine))
				&& oShdColor
				&& !oShdColor.IsAuto())
			{
				pGraphics.Start_Command(AscFormat.DRAW_COMMAND_LINE, this.Lines[CurLine], CurLine, AscFormat.CLineStructure_DrawType_ParagraphBackgrounds)

				var TempTop    = this.Lines[CurLine].Top;
				var TempBottom = this.Lines[CurLine].Bottom;

				if (0 === CurLine)
				{
					// We fill the background before the paragraph only if this paragraph is not the first
					// on the page, the previous paragraph also has a non-empty background and the current and previous
					// paragraphs have matching right and left background borders.

					let prevEl = this.Get_DocumentPrev();
					let prevPr = null;

					let prevLeft  = 0;
					let prevRight = 0;
					let curLeft   = paraPr.Bidi ? paraPr.Ind.Right : Math.min(paraPr.Ind.Left, paraPr.Ind.Left + paraPr.Ind.FirstLine);
					let curRight  = paraPr.Bidi ? Math.min(paraPr.Ind.Left, paraPr.Ind.Left + paraPr.Ind.FirstLine) : paraPr.Ind.Right;
					if (prevEl && prevEl.IsParagraph())
					{
						prevPr    = prevEl.Get_CompiledPr2().ParaPr;
						prevLeft  = prevPr.Bidi ? prevPr.Ind.Right : Math.min(prevPr.Ind.Left, prevPr.Ind.Left + prevPr.Ind.FirstLine);
						prevRight = prevPr.Bidi ? Math.min(prevPr.Ind.Left, prevPr.Ind.Left + prevPr.Ind.FirstLine) : prevPr.Ind.Right;
					}

					// If this paragraph is in a group of paragraphs with identical borders (with at least one
					// non-empty), and it is not the first, then we fill together with the spacing before the paragraph
					if (true === paraPr.Brd.First)
					{
						// If the next element is a table, then prevPr = null
						if (!prevEl
							|| this.IsStartFromNewPage()
							|| !prevPr
							|| Asc.c_oAscShdNil === prevPr.Shd.Value
							|| Math.abs(prevLeft - curLeft) > AscWord.EPSILON
							|| Math.abs(curRight - prevRight) > AscWord.EPSILON
							|| false === this.Internal_Is_NullBorders(prevPr.Brd)
							|| false === this.Internal_Is_NullBorders(paraPr.Brd))
						{
							if (false === this.IsStartFromNewPage() || !prevEl)
								TempTop += paraPr.Spacing.Before;
						}
					}
				}

				if (this.Lines.length - 1 === CurLine)
				{
					// We fill the background after the paragraph only if this paragraph is not the last
					// on the page, the next paragraph also has a non-empty background and the current and next
					// paragraphs have matching right and left background borders.

					let nextEl = this.Get_DocumentNext();
					let nextPr = null;

					let nextLeft  = 0;
					let nextRight = 0;
					let curLeft   = paraPr.Bidi ? paraPr.Ind.Right : Math.min(paraPr.Ind.Left, paraPr.Ind.Left + paraPr.Ind.FirstLine);
					let curRight  = paraPr.Bidi ? Math.min(paraPr.Ind.Left, paraPr.Ind.Left + paraPr.Ind.FirstLine) : paraPr.Ind.Right;
					if (nextEl && nextEl.IsParagraph())
					{
						nextPr    = nextEl.Get_CompiledPr2().ParaPr;
						nextLeft  = nextPr.Bidi ? nextPr.Ind.Right : Math.min(nextPr.Ind.Left, nextPr.Ind.Left + nextPr.Ind.FirstLine);
						nextRight = nextPr.Bidi ? Math.min(nextPr.Ind.Left, nextPr.Ind.Left + nextPr.Ind.FirstLine) : nextPr.Ind.Right;
					}

					if (nextEl && nextEl.IsParagraph() && nextEl.IsStartFromNewPage())
					{
						TempBottom = this.Lines[CurLine].Y + this.Lines[CurLine].Metrics.Descent + this.Lines[CurLine].Metrics.LineGap;
					}
					// If this paragraph is in a group of paragraphs with identical borders (with at least one
					// non-empty), and it is not the last, then we fill together with the spacing after the paragraph
					else if (true === paraPr.Brd.Last)
					{
						// If the next element is a table, then nextPr = null
						if (!nextEl
							|| nextEl.IsStartFromNewPage()
							|| !nextPr
							|| Asc.c_oAscShdNil === nextPr.Shd.Value
							|| Math.abs(nextLeft - curLeft) > AscWord.EPSILON
							|| Math.abs(curRight - nextRight) > AscWord.EPSILON
							|| false === this.Internal_Is_NullBorders(nextPr.Brd)
							|| false === this.Internal_Is_NullBorders(paraPr.Brd))
							TempBottom -= paraPr.Spacing.After;
					}
				}

				let isRtl = Pr.ParaPr.Bidi;

				let x0 = this.Lines[CurLine].Ranges[CurRange].X;
				let x1 = this.Lines[CurLine].Ranges[CurRange].getXEndOrigin();
				let rangeCount = this.Lines[CurLine].Ranges.length;

				if ((0 === CurRange && isRtl) || (rangeCount - 1 === CurRange && !isRtl))
				{
					let x_right = this.Pages[CurPage].XLimit - (isRtl ? Math.min(Pr.ParaPr.Ind.Left, Pr.ParaPr.Ind.Left + Pr.ParaPr.Ind.FirstLine) : Pr.ParaPr.Ind.Right);
					x1 = Math.max(x1, x_right);

					if (Pr.ParaPr.Brd.Right.Value === border_Single)
						x1 += 0.5 + Pr.ParaPr.Brd.Right.Size + Pr.ParaPr.Brd.Right.Space;
					else
						x1 += 0.5;
				}

				if ((0 === CurRange && !isRtl) || (rangeCount - 1 === CurRange && isRtl))
				{
					let x_left = this.Pages[CurPage].X + (isRtl ? Pr.ParaPr.Ind.Right : Math.min(Pr.ParaPr.Ind.Left, Pr.ParaPr.Ind.Left + Pr.ParaPr.Ind.FirstLine));
					x0 = Math.min(x0, x_left);

					if (Pr.ParaPr.Brd.Left.Value === border_Single)
						x0 -= 0.5 + Pr.ParaPr.Brd.Left.Size + Pr.ParaPr.Brd.Left.Space;
					else
						x0 -= 0.5;
				}

				pGraphics.b_color1(oShdColor.r, oShdColor.g, oShdColor.b, 255);

				if (pGraphics.SetShd)
					pGraphics.SetShd(Pr.ParaPr.Shd);

				pGraphics.rect(x0, this.Pages[CurPage].Y + TempTop, x1 - x0, TempBottom - TempTop);
				pGraphics.df();

				pGraphics.End_Command();
			}

			//----------------------------------------------------------------------------------------------------------
			// Draw the InlineSdt highlight
			//----------------------------------------------------------------------------------------------------------
			var isFormShd = false;
			var oInlineSdt, isForm, oFormShd;
			for (var nSdtIndex = 0, nSdtCount = PDSH.InlineSdt.length; nSdtIndex < nSdtCount; ++nSdtIndex)
			{
				oInlineSdt = PDSH.InlineSdt[nSdtIndex];
				isForm     = oInlineSdt.IsForm();
				oFormShd   = isForm ? oInlineSdt.GetFormShd() : null;

				if ((oFormShd && !oFormShd.IsNil()) || oInlineSdt.getShdColor())
				{
					isFormShd = true;
					break;
				}
			}

			if (SdtHighlightColor || FormsHighlight || isFormShd)
			{
				var oSdtBounds;
				let currentColor = new AscWord.CDocumentColorA(-1, -1, -1, 255);
				let shdColor = null;

				let isDrawFormHighlight = !pGraphics.isPrintMode && !isAllRolesFilled;
				if (true === LogicDocument.ForceDrawFormHighlight)
					isDrawFormHighlight = true;
				else if (false === LogicDocument.ForceDrawFormHighlight)
					isDrawFormHighlight = false;

				for (var nSdtIndex = 0, nSdtCount = PDSH.InlineSdt.length; nSdtIndex < nSdtCount; ++nSdtIndex)
				{
					oInlineSdt = PDSH.InlineSdt[nSdtIndex];
					isForm     = oInlineSdt.IsForm();
					oSdtBounds = PDSH.InlineSdt[nSdtIndex].GetRangeBounds(CurLine, CurRange);
					oFormShd   = isForm ? oInlineSdt.GetFormShd() : null;
					shdColor   = oInlineSdt.getShdColor();

					if (-1 !== fixedForms.indexOf(oInlineSdt) || oInlineSdt.IsFixedForm())
						continue;

					if (isForm && pGraphics.isPdf() && !pGraphics.isPrintMode)
						continue;

					if (!isDrawFormHighlight && isForm && (!oFormShd || oFormShd.IsNil()))
						continue;
					
					let formHighlightColor;
					if (oFormShd && !oFormShd.IsNil())
					{
						var oFormShdColor     = oFormShd.GetSimpleColor(this.GetTheme(), this.GetColorMap());
						var oFormShdColorDark = new CDocumentColor(oFormShdColor.r * (201 / 255) | 0, oFormShdColor.g * (225 / 255) | 0, oFormShdColor.b, 255);

						if (oInlineSdt.IsCurrentComplexForm() || !isDrawFormHighlight)
						{
							if (!currentColor.isEqualRgb(oFormShdColor))
							{
								pGraphics.b_color1(oFormShdColor.r, oFormShdColor.g, oFormShdColor.b, 255);
								currentColor.setRgb(oFormShdColor);
							}
						}
						else
						{
							if ((formHighlightColor = oInlineSdt.GetFormHighlightColor(FormsHighlight)))
							{
								if (!currentColor.isEqualRgb(formHighlightColor))
								{
									pGraphics.b_color1(formHighlightColor.r, formHighlightColor.g, formHighlightColor.b, 255);
									currentColor.setRgb(formHighlightColor);
								}
							}
							else if (!currentColor.isEqualRgb(oFormShdColorDark))
							{
								pGraphics.b_color1(oFormShdColorDark.r, oFormShdColorDark.g, oFormShdColorDark.b, 255);
								currentColor.setRgb(oFormShdColorDark);
							}
						}
					}
					else if (isForm && (formHighlightColor = oInlineSdt.GetFormHighlightColor(FormsHighlight)) && !oInlineSdt.IsCurrentComplexForm())
					{
						if (!currentColor.isEqualRgb(formHighlightColor))
						{
							pGraphics.b_color1(formHighlightColor.r, formHighlightColor.g, formHighlightColor.b, 255);
							currentColor.setRgb(formHighlightColor);
						}
					}
					else if (shdColor)
					{
						if (!currentColor.isEqual(shdColor))
						{
							pGraphics.b_color1(shdColor.r, shdColor.g, shdColor.b, shdColor.a);
							currentColor.setRgba(shdColor);
						}
					}
					else if (!isForm && SdtHighlightColor)
					{
						if (!currentColor.isEqualRgb(SdtHighlightColor))
						{
							pGraphics.b_color1(SdtHighlightColor.r, SdtHighlightColor.g, SdtHighlightColor.b, 255);
							currentColor.setRgb(SdtHighlightColor);
						}
					}
					else
					{
						continue;
					}

					if (oSdtBounds)
					{
						pGraphics.rect(oSdtBounds.X, oSdtBounds.Y, oSdtBounds.W, oSdtBounds.H);
						pGraphics.df();
					}
				}
			}
			//----------------------------------------------------------------------------------------------------------
			// Draw the text fill
			//----------------------------------------------------------------------------------------------------------

			pGraphics.Start_Command(AscFormat.DRAW_COMMAND_LINE, this.Lines[CurLine], CurLine, AscFormat.CLineStructure_DrawType_Backgrounds);

			var aShd    = PDSH.Shd;
			var Element = aShd.Get_Next();
			while (null != Element)
			{
				pGraphics.b_color1(Element.r, Element.g, Element.b, Element.a);
				if (pGraphics.SetShd)
				{
					pGraphics.SetShd(Element.Additional2);
				}
				pGraphics.rect(Element.x0, Element.y0, Element.x1 - Element.x0, Element.y1 - Element.y0);
				pGraphics.df();
				Element = aShd.Get_Next();
			}

			//----------------------------------------------------------------------------------------------------------
			// Draw the text highlight
			//----------------------------------------------------------------------------------------------------------
			var aMMFields = PDSH.MMFields;
			var Element   = pGraphics.isPdf() ? null : aMMFields.Get_Next();
			while (null != Element)
			{
				pGraphics.drawMailMergeField(Element.x0, Element.y0, Element.x1 - Element.x0, Element.y1 - Element.y0, Element);
				Element = aMMFields.Get_Next();
			}

			//----------------------------------------------------------------------------------------------------------
			// Fill of complex fields
			//----------------------------------------------------------------------------------------------------------
			var aCFields = PDSH.CFields;
			var Element  = pGraphics.isPdf() ? null : aCFields.Get_Next();
			while (null != Element)
			{
				pGraphics.drawMailMergeField(Element.x0, Element.y0, Element.x1 - Element.x0, Element.y1 - Element.y0, Element);
				Element = aCFields.Get_Next();
			}
			pGraphics.End_Command();
			//----------------------------------------------------------------------------------------------------------
			// Draw the text highlight
			//----------------------------------------------------------------------------------------------------------
			pGraphics.Start_Command(AscFormat.DRAW_COMMAND_LINE, this.Lines[CurLine], CurLine, AscFormat.CLineStructure_DrawType_Highlights);

			var aHigh   = PDSH.High;
			var Element = aHigh.Get_Next();
			while (null != Element)
			{
				if (!pGraphics.set_fillColor)
				{
					pGraphics.b_color1(Element.r, Element.g, Element.b, 255);
				}
				else
				{
					pGraphics.set_fillColor(Element.r, Element.g, Element.b);
				}
				pGraphics.rect(Element.x0, Element.y0, Element.x1 - Element.x0, Element.y1 - Element.y0, Element.Additional2);
				pGraphics.df();
				if (pGraphics.m_bIsTextDrawer)
				{
					pGraphics.addGroundElement(Element);
				}
				Element = aHigh.Get_Next();
			}
			pGraphics.End_Command();
			pGraphics.Start_Command(AscFormat.DRAW_COMMAND_LINE, this.Lines[CurLine], CurLine, AscFormat.CLineStructure_DrawType_Backgrounds);
			//----------------------------------------------------------------------------------------------------------
			// Draw the highlight of allowed areas
			//----------------------------------------------------------------------------------------------------------
			if (!pGraphics.isPrintMode && !pGraphics.isPdf())
			{
				let aPerm = PDSH.Perm;
				Element   = aPerm.Get_Next();
				while (null != Element)
				{
					if (!pGraphics.set_fillColor)
						pGraphics.b_color1(Element.r, Element.g, Element.b, 255);
					else
						pGraphics.set_fillColor(Element.r, Element.g, Element.b);
					
					
					pGraphics.rect(Element.x0, Element.y0, Element.x1 - Element.x0, Element.y1 - Element.y0);
					pGraphics.df();
					Element = aPerm.Get_Next();
				}
			}
			//----------------------------------------------------------------------------------------------------------
			// Draw comments
			//----------------------------------------------------------------------------------------------------------
			var aComm                 = PDSH.Comm;
			Element                   = pGraphics.isPdf() ? null : aComm.Get_Next();
			var ParentInvertTransform = Element && this.Get_ParentTextInvertTransform();
			while (null != Element)
			{
				if (!pGraphics.set_fillColor)
					pGraphics.b_color1(Element.r, Element.g, Element.b, 255);
				else
					pGraphics.set_fillColor(Element.r, Element.g, Element.b);
				
				pGraphics.drawCommentArea(Element.x0, Element.y0, Element.x1 - Element.x0, Element.y1 - Element.y0);
				DocumentComments.Add_DrawingRect(Element.x0, Element.y0, Element.x1 - Element.x0, Element.y1 - Element.y0, Page_abs, Element.Additional.CommentId, ParentInvertTransform);
				Element = aComm.Get_Next();
			}

			pGraphics.End_Command();

			//----------------------------------------------------------------------------------------------------------
			// Draw the co-editing highlight
			//----------------------------------------------------------------------------------------------------------
			var aColl = PDSH.Coll;
			Element   = aColl.Get_Next();
			while (null != Element)
			{
				pGraphics.drawCollaborativeChanges(Element.x0, Element.y0, Element.x1 - Element.x0, Element.y1 - Element.y0, Element);
				Element = aColl.Get_Next();
			}

			//----------------------------------------------------------------------------------------------------------
			// Draw the search highlight
			//----------------------------------------------------------------------------------------------------------
			var aFind = PDSH.Find;
			Element   = aFind.Get_Next();
			while (null != Element)
			{
				pGraphics.drawSearchResult(Element.x0, Element.y0, Element.x1 - Element.x0, Element.y1 - Element.y0);
				Element = aFind.Get_Next();
			}

			//----------------------------------------------------------------------------------------------------------
			// For export to PDF
			//----------------------------------------------------------------------------------------------------------
			if (pGraphics && pGraphics.AddHyperlink && pGraphics.AddLink)
			{
				var aHypers = PDSH.HyperCF;
				Element     = aHypers.Get_Next();
				while (Element)
				{
					var oCF = Element.Additional.HyperlinkCF;

					var sValue  = oCF.GetValue();
					var sAnchor = oCF.GetAnchor();

					var _l = Element.x0;
					var _t = Element.y0;
					var _r = Element.x1;
					var _b = Element.y1;

					if (Math.abs(_b - _t) < 0.001 || Math.abs(_r - _l) < 0.001)
					{
						Element = aHypers.Get_Next();
						continue;
					}

					var oTransform = this.Get_ParentTextTransform();

					if (oTransform)
					{
						var x1 = oTransform.TransformPointX(_l, _t);
						var y1 = oTransform.TransformPointY(_l, _t);
						var x2 = oTransform.TransformPointX(_r, _t);
						var y2 = oTransform.TransformPointY(_r, _t);
						var x3 = oTransform.TransformPointX(_r, _b);
						var y3 = oTransform.TransformPointY(_r, _b);
						var x4 = oTransform.TransformPointX(_l, _b);
						var y4 = oTransform.TransformPointY(_l, _b);

						_l = Math.min(x1, x2, x3, x4);
						_r = Math.max(x1, x2, x3, x4);
						_t = Math.min(y1, y2, y3, y4);
						_b = Math.max(y1, y2, y3, y4);
					}

					if (oCF.IsTopOfDocument())
					{
						pGraphics.AddLink(_l, _t, _r - _l, _b - _t, 0, 0, 0);
					}
					else if (sValue)
					{
						if (AscCommon.IsLinkPPAction(sValue))
						{
							let oLogicDocument	= Asc.editor.private_GetLogicDocument();
							let nCurPage		= Asc.editor.isPdfEditor() ? oLogicDocument.GetCurPage() : oLogicDocument.Get_CurPage();
							let nPagesCount		= Asc.editor.isPdfEditor() ? oLogicDocument.GetPagesCount() : oLogicDocument.GetSlidesCount();
							
							if (sValue == "ppaction://hlinkshowjump?jump=firstslide")
							{
								pGraphics.AddLink(_l, _t, _r - _l, _b - _t, 0, 0, 0);
							}
							else if (sValue == "ppaction://hlinkshowjump?jump=lastslide")
							{
								pGraphics.AddLink(_l, _t, _r - _l, _b - _t, 0, 0, nPagesCount - 1);
							}
							else if (sValue == "ppaction://hlinkshowjump?jump=nextslide")
							{
								pGraphics.AddLink(_l, _t, _r - _l, _b - _t, 0, 0, nCurPage + 1);
							}
							else if (sValue == "ppaction://hlinkshowjump?jump=previousslide")
							{
								pGraphics.AddLink(_l, _t, _r - _l, _b - _t, 0, 0, nCurPage - 1);
							}
							else
							{
								let mask	= "ppaction://hlinksldjumpslide";
								let posNum	= sValue.indexOf(mask);
								if (0 == posNum)
								{
									let pageNum = parseInt(sValue.substring(mask.length));
									pGraphics.AddLink(_l, _t, _r - _l, _b - _t, 0, 0, pageNum);
								}
							}
						}
						else {
							var _sValue = sAnchor ? sValue + "#" + sAnchor : sValue;
							pGraphics.AddHyperlink(_l, _t, _r - _l, _b - _t, _sValue, _sValue);
						}
					}
					else if (sAnchor)
					{
						var oLogicDocument = this.GetLogicDocument();
						var oBookmark;
						if(oLogicDocument && oLogicDocument.BookmarksManager)
						{
							oBookmark = oLogicDocument.BookmarksManager.GetBookmarkByName(sAnchor);
						}
						if (oBookmark)
						{
							var oBookmarkPos = oBookmark[0].GetDestinationXY();
							if (oBookmarkPos)
							{
								var _dx = oBookmarkPos.X;
								var _dy = oBookmarkPos.Y;

								if (oBookmarkPos.Transform)
								{
									_dx = oBookmarkPos.Transform.TransformPointX(oBookmarkPos.X, oBookmarkPos.Y);
									_dy = oBookmarkPos.Transform.TransformPointY(oBookmarkPos.X, oBookmarkPos.Y);
								}

								pGraphics.AddLink(_l, _t, _r - _l, _b - _t, _dx, _dy, oBookmarkPos.PageNum);
							}
						}
					}

					Element = aHypers.Get_Next();
				}
			}
		}

		pGraphics.Start_Command(AscFormat.DRAW_COMMAND_LINE, this.Lines[CurLine], CurLine, AscFormat.CLineStructure_DrawType_Borders);

		//----------------------------------------------------------------------------------------------------------
		// Draw the side lines of the paragraph border
		//----------------------------------------------------------------------------------------------------------
		if (true === bDrawBorders && ( ( this.Pages.length - 1 === CurPage ) || ( CurLine < this.Pages[CurPage + 1].FirstLine ) ))
		{
			let x0 = this.Lines[CurLine].Ranges[0].X;
			let x1 = this.Lines[CurLine].Ranges[this.Lines[CurLine].Ranges.length - 1].getXEndOrigin();

			if (Pr.ParaPr.Bidi)
			{
				x0 = Math.min(x0, this.Pages[CurPage].X + Pr.ParaPr.Ind.Right);
				x1 = Math.max(x1, this.Pages[CurPage].XLimit - Pr.ParaPr.Ind.Left, this.Pages[CurPage].XLimit - Pr.ParaPr.Ind.Left - Pr.ParaPr.Ind.FirstLine);
			}
			else
			{
				x0 = Math.min(x0, this.Pages[CurPage].X + Pr.ParaPr.Ind.Left, this.Pages[CurPage].X + Pr.ParaPr.Ind.Left + Pr.ParaPr.Ind.FirstLine);
				x1 = Math.max(x1, this.Pages[CurPage].XLimit - Pr.ParaPr.Ind.Right);
			}

			if (this.Is_LineDropCap())
				x1 = x0 + this.Get_LineDropCapWidth();

			let TempTop    = this.Lines[CurLine].Top;
			let TempBottom = this.Lines[CurLine].Bottom;

			if (0 === CurLine)
			{
				if (Pr.ParaPr.Brd.Top.Value === border_Single || Asc.c_oAscShdClear === Pr.ParaPr.Shd.Value)
				{
					if ((true === Pr.ParaPr.Brd.First && this.private_CheckNeedBeforeSpacing(CurPage, this.Parent, this.GetAbsolutePage(CurPage), Pr.ParaPr)) ||
						(true !== Pr.ParaPr.Brd.First && ((0 === CurPage && null === this.Get_DocumentPrev()) || (1 === CurPage && true === this.IsStartFromNewPage()))))
						TempTop += Pr.ParaPr.Spacing.Before;
				}
			}

			if (this.Lines.length - 1 === CurLine)
			{
				let NextEl = this.GetNextDocumentElement();
				while (NextEl && NextEl.IsBlockLevelSdt())
				{
					NextEl = NextEl.GetElement(0);
				}

				if (NextEl && NextEl.IsParagraph() && NextEl.IsStartFromNewPage())
					TempBottom = this.Lines[CurLine].Y + this.Lines[CurLine].Metrics.Descent + this.Lines[CurLine].Metrics.LineGap;
				else if ((true === Pr.ParaPr.Brd.Last || (NextEl && (!NextEl.IsParagraph() || true === NextEl.private_IsEmptyPageWithBreak(0)))) && ( Pr.ParaPr.Brd.Bottom.Value === border_Single || Asc.c_oAscShdClear === Pr.ParaPr.Shd.Value ))
					TempBottom -= Pr.ParaPr.Spacing.After;
			}


			if (Pr.ParaPr.Brd.Right.Value === border_Single)
			{
				let RGBA = Pr.ParaPr.Brd.Right.Get_Color(this);
				pGraphics.p_color(RGBA.r, RGBA.g, RGBA.b, 255);
				pGraphics.SetBorder(Pr.ParaPr.Brd.Right);
				pGraphics.drawVerLine(c_oAscLineDrawingRule.Right, x1 + 0.5 + Pr.ParaPr.Brd.Right.Size + Pr.ParaPr.Brd.Right.Space, this.Pages[CurPage].Y + TempTop, this.Pages[CurPage].Y + TempBottom, Pr.ParaPr.Brd.Right.Size);
			}

			if (Pr.ParaPr.Brd.Left.Value === border_Single)
			{
				let RGBA = Pr.ParaPr.Brd.Left.Get_Color(this);
				pGraphics.p_color(RGBA.r, RGBA.g, RGBA.b, 255);
				pGraphics.SetBorder(Pr.ParaPr.Brd.Left);
				pGraphics.drawVerLine(c_oAscLineDrawingRule.Left, x0 - 0.5 - Pr.ParaPr.Brd.Left.Size - Pr.ParaPr.Brd.Left.Space, this.Pages[CurPage].Y + TempTop, this.Pages[CurPage].Y + TempBottom, Pr.ParaPr.Brd.Left.Size);
			}
		}
		pGraphics.End_Command();
	}
};
Paragraph.prototype.drawRunContentElements = function(CurPage, pGraphics, drawState)
{
	let PDSE = drawState.getRunElementState();
	
	var StartLine = this.Pages[CurPage].StartLine;
	var EndLine   = this.Pages[CurPage].EndLine;
	
	let Theme    = drawState.getTheme();
	let ColorMap = drawState.getColorMap();
	let Pr       = drawState.getParagraphCompiledPr();
	
	PDSE.resetPage(CurPage);
	for (var CurLine = StartLine; CurLine <= EndLine; CurLine++)
	{
		var Line        = this.Lines[CurLine];
		var RangesCount = Line.Ranges.length;

		pGraphics.Start_Command(AscFormat.DRAW_COMMAND_LINE, Line, CurLine, AscFormat.CLineStructure_DrawType_Content);

		var Y = this.Pages[CurPage].Y + this.Lines[CurLine].Y;
		var X = this.Pages[CurPage].X;

		if (this.LineNumbersInfo
			&& (1 === RangesCount || (RangesCount > 1 && (Line.Ranges[0].W > 0.001 || Line.Ranges[0].WEnd > 0.001)))
			&& (!(Line.Info & paralineinfo_Empty) || (Line.Info & paralineinfo_End) || !(Line.Info & paralineinfo_BreakPage))
			&& (!(Line.Info & paralineinfo_Empty) || !(Line.Info & paralineinfo_End) || undefined === this.Get_SectionPr()))
		{
			this.private_DrawLineNumber(X, Y, pGraphics, this.LineNumbersInfo.StartNum + CurLine + 1, Theme, ColorMap, CurPage, CurLine);
		}
		
		PDSE.resetLine(CurLine, Y, Y - Line.Metrics.Ascent, Y + Line.Metrics.Descent);
		for (var CurRange = 0; CurRange < RangesCount; CurRange++)
		{
			X = this.Lines[CurLine].Ranges[CurRange].XVisible;

			var Range = Line.Ranges[CurRange];
			
			PDSE.beginRange(CurRange, X);
			
			var StartPos = Range.StartPos;
			var EndPos   = Range.EndPos;
			
			for (var Pos = StartPos; Pos <= EndPos; Pos++)
			{
				var Item = this.Content[Pos];
				PDSE.CurPos.Update(Pos, 0);
				Item.Draw_Elements(PDSE);
			}
			
			PDSE.endRange();
		}

		pGraphics.End_Command();
	}
};
Paragraph.prototype.drawRunContentLines = function(CurPage, pGraphics, drawState)
{
	let PDSL = drawState.getLineState();
	PDSL.resetPage(CurPage);
	
	var Page = this.Pages[CurPage];

	var StartLine = Page.StartLine;
	var EndLine   = Page.EndLine;

	var RunPrReview = null;

	var arrRunReviewAreasColors = [];
	var arrRunReviewAreas       = [];
	var arrRunReviewRects       = [];
	let runReviewLineW          = [];

	var oCurForm = null;
	var arrFormAreasColors = [];
	var arrFormAreas       = [];
	var arrFormRects       = [];
	let formLineW          = [];
	
	let drawRunPrReview = !pGraphics.isPrintMode && !pGraphics.isPdf();

	for (var CurLine = StartLine; CurLine <= EndLine; CurLine++)
	{
		var Line        = this.Lines[CurLine];
		var lineMetrics = Line.Metrics;
		
		let lineY0 = (Page.Y + Line.Y - lineMetrics.TextAscent);
		let lineY1 = (Page.Y + Line.Y + lineMetrics.TextDescent);

		var Baseline        = Page.Y + Line.Y;
		var UnderlineOffset = lineMetrics.TextDescent * 0.4;

		PDSL.resetLine(CurLine, Baseline, UnderlineOffset, lineY0, lineY1);

		// First we analyze the given line: into the arrays aStrikeout, aDStrikeout, aUnderline
		// aSpelling we save the start and end positions of long runs of identical settings of strikethrough,
		// double strikethrough, underline and spelling underline.

		var RangesCount = Line.Ranges.length;
		for (var CurRange = 0; CurRange < RangesCount; CurRange++)
		{
			var Range = Line.Ranges[CurRange];
			var X     = Range.XVisible;
			
			PDSL.beginRange(CurRange, X, Range.Spaces);
			
			var StartPos = Range.StartPos;
			var EndPos   = Range.EndPos;

			// TODO: The numbering is underlined and struck through in Draw_Elements, it would be good to move it here
			if (this.Numbering.checkRange(CurRange, CurLine) && !this.isRtlDirection())
				PDSL.X += this.Numbering.WidthVisible;

			for (var Pos = StartPos; Pos <= EndPos; Pos++)
			{
				PDSL.CurPos.Update(Pos, 0);
				PDSL.CurDepth = 1;

				var Item = this.Content[Pos];
				Item.Draw_Lines(PDSL);
			}
			
			PDSL.endRange();
		}

		var aStrikeout  = PDSL.Strikeout;
		var aDStrikeout = PDSL.DStrikeout;
		var aUnderline  = PDSL.Underline;
		var aSpelling   = PDSL.Spelling;
		var aRunReview  = PDSL.RunReview;
		var aCollChange = PDSL.CollChange;
		var aDUnderline = PDSL.DUnderline;
		var aFormBorder = PDSL.FormBorder;

		// Draw the strikethrough
		pGraphics.Start_Command(AscFormat.DRAW_COMMAND_LINE, Line, CurLine, AscFormat.CLineStructure_DrawType_Strikeouts);
		var Element = aStrikeout.Get_Next();
		while (null != Element)
		{
			if (pGraphics.m_bIsTextDrawer)
			{
				pGraphics.SetAdditionalProps(Element.Additional2);
			}

			pGraphics.p_color(Element.r, Element.g, Element.b, 255);
			pGraphics.drawHorLine(c_oAscLineDrawingRule.Top, Element.y0, Element.x0, Element.x1, Element.w);
			if (pGraphics.m_bIsTextDrawer)
			{
				pGraphics.addGroundElement(Element);
			}
			Element = aStrikeout.Get_Next();
		}
		pGraphics.End_Command();

		// Draw the double strikethrough
		pGraphics.Start_Command(AscFormat.DRAW_COMMAND_LINE, Line, CurLine, AscFormat.CLineStructure_DrawType_DStrikeouts);
		Element = aDStrikeout.Get_Next();
		while (null != Element)
		{
			if (pGraphics.m_bIsTextDrawer)
			{
				pGraphics.SetAdditionalProps(Element.Additional2);
			}

			pGraphics.p_color(Element.r, Element.g, Element.b, 255);
			pGraphics.drawHorLine2(c_oAscLineDrawingRule.Top, Element.y0, Element.x0, Element.x1, Element.w);
			if (pGraphics.m_bIsTextDrawer)
			{
				pGraphics.addGroundElement(Element);
			}
			Element = aDStrikeout.Get_Next();
		}
		pGraphics.End_Command();

		// Draw the underline
		pGraphics.Start_Command(AscFormat.DRAW_COMMAND_LINE, Line, CurLine, AscFormat.CLineStructure_DrawType_Underlines);
		aUnderline.Correct_w_ForUnderline();
		Element = aUnderline.Get_Next();
		while (null != Element)
		{
			if (pGraphics.m_bIsTextDrawer)
			{
				pGraphics.SetAdditionalProps(Element.Additional2);
			}

			pGraphics.p_color(Element.r, Element.g, Element.b, 255);
			pGraphics.drawHorLine(0, Element.y0, Element.x0, Element.x1, Element.w);
			if (pGraphics.m_bIsTextDrawer)
			{
				pGraphics.addGroundElement(Element);
			}
			Element = aUnderline.Get_Next();
		}
		pGraphics.End_Command();

		pGraphics.Start_Command(AscFormat.DRAW_COMMAND_LINE, Line, CurLine, AscFormat.CLineStructure_DrawType_DUnderlines);
		Element = aDUnderline.Get_Next();
		while (null != Element)
		{
			if (pGraphics.m_bIsTextDrawer)
			{
				pGraphics.SetAdditionalProps(Element.Additional2);
			}

			pGraphics.p_color(Element.r, Element.g, Element.b, 255);
			pGraphics.drawHorLine2(c_oAscLineDrawingRule.Top, Element.y0, Element.x0, Element.x1, Element.w);
			if (pGraphics.m_bIsTextDrawer)
			{
				pGraphics.addGroundElement(Element);
			}
			Element = aDUnderline.Get_Next();
		}
		pGraphics.End_Command();

		pGraphics.Start_Command(AscFormat.DRAW_COMMAND_LINE, Line, CurLine, AscFormat.CLineStructure_DrawType_Foregrounds)
		if (drawRunPrReview)
		{
			// Draw a red rect around the changed runs
			var arrRunReviewRectsLine = [];
			Element                   = aRunReview.Get_NextForward();
			while (null !== Element)
			{
				if (null === RunPrReview || true !== RunPrReview.Is_Equal(Element.Additional.RunPr))
				{
					if (arrRunReviewRectsLine.length > 0 && arrRunReviewRects)
					{
						arrRunReviewRects.push(arrRunReviewRectsLine);
						arrRunReviewRectsLine = [];
					}
					RunPrReview       = Element.Additional.RunPr;
					arrRunReviewRects = [];
					arrRunReviewAreas.push(arrRunReviewRects);
					arrRunReviewAreasColors.push(new AscWord.CDocumentColorA(Element.r, Element.g, Element.b, 255));
					runReviewLineW.push(0);
				}

				arrRunReviewRectsLine.push({
					X    : Element.x0,
					Y    : Page.Y + Line.Y - Line.Metrics.TextAscent,
					W    : Element.x1 - Element.x0,
					H    : Line.Metrics.TextDescent + Line.Metrics.TextAscent + Line.Metrics.LineGap,
					Page : 0
				});
				Element = aRunReview.Get_NextForward();
			}

			if (arrRunReviewRectsLine.length > 0)
				arrRunReviewRects.push(arrRunReviewRectsLine);

			// Draw a rect around the changed runs (changed by another user)
			Element = aCollChange.Get_Next();
			while (null !== Element)
			{
				pGraphics.p_color(Element.r, Element.g, Element.b, 255);
				pGraphics.AddSmartRect(Element.x0, Page.Y + Line.Top, Element.x1 - Element.x0, Line.Bottom - Line.Top, 0);
				Element = aCollChange.Get_Next();
			}
            // Draw the spelling underline
            if (this.IsSpellingUse() && !(pGraphics.IsThumbnail === true || pGraphics.IsDemonstrationMode === true || AscCommon.IsShapeToImageConverter))
            {
				let drawingDocument = this.getDrawingDocument();
				if(drawingDocument)
				{
					pGraphics.p_color(255, 0, 0, 255);
					let SpellingW = drawingDocument.GetMMPerDot(1);
					Element       = aSpelling.Get_Next();
					while (null != Element)
					{
						pGraphics.DrawSpellingLine(Element.y0, Element.x0, Element.x1, SpellingW);
						Element = aSpelling.Get_Next();
					}
				}
            }
		}

		Element = aFormBorder.Get_NextForward();
		if (Element)
		{
			if (this.IsInFixedForm() && this.GetInnerForm())
			{
				pGraphics.RemoveLastClip && pGraphics.RemoveLastClip();

				var isIntegerGrid = pGraphics.GetIntegerGrid();
				if (!isIntegerGrid)
				{
					pGraphics.SaveGrState();
					pGraphics.SetIntegerGrid(true);
				}

				var oForm   = this.GetInnerForm();
				var oBounds = oForm.GetFixedFormBounds();
				var nFormX0 = oBounds.X + 0.001;
				var nFormX1 = oBounds.X + oBounds.W - 0.001;
				var nFormY0 = oBounds.Y + 0.001;
				var nFormY1 = oBounds.Y + oBounds.H - 0.001;

				pGraphics.p_color(Element.r, Element.g, Element.b, 255);
				pGraphics.drawHorLineExt(c_oAscLineDrawingRule.Top, nFormY0, nFormX0, nFormX1, Element.w, 0, 0);
				pGraphics.drawHorLineExt(c_oAscLineDrawingRule.Bottom, nFormY1, nFormX0, nFormX1, Element.w, 0, 0);
				pGraphics.drawVerLine(c_oAscLineDrawingRule.Left, nFormX0, nFormY0, nFormY1, Element.w);
				pGraphics.drawVerLine(c_oAscLineDrawingRule.Right, nFormX1, nFormY0, nFormY1, Element.w);

				if (Element.Additional && -1 !== Element.Additional.Comb)
				{
					var nCombMax = Element.Additional.Comb;
					var nInterStep = oBounds.W / nCombMax;
					var nInterX    = nFormX0;
					for (var nInterIndex = 0, nIntersCount = nCombMax - 1; nInterIndex < nIntersCount; ++nInterIndex)
					{
						nInterX += nInterStep;
						pGraphics.drawVerLine(c_oAscLineDrawingRule.Center, nInterX, nFormY0, nFormY1, Element.w);
					}
				}

				if (!isIntegerGrid)
					pGraphics.RestoreGrState();

				pGraphics.RestoreLastClip && pGraphics.RestoreLastClip();
			}
			else
			{
				var arrFormRectsLine = [];
				while (Element)
				{
					var nFormY0, nFormY1;
					if (undefined !== Element.Additional.Y)
					{
						nFormY0 = Element.Additional.Y;
						nFormY1 = Element.Additional.Y + Element.Additional.H;
					}
					else
					{
						nFormY0 = Page.Y + Line.Y - Line.Metrics.Ascent;
						nFormY1 = Page.Y + Line.Y + Line.Metrics.Descent;
					}

					if (Element.Additional && -1 !== Element.Additional.Comb)
					{
						if (oCurForm)
						{
							if (arrFormRectsLine.length > 0 && arrFormRects)
							{
								arrFormRects.push(arrFormRectsLine);
								arrFormRectsLine = [];
							}
							oCurForm = null;
						}

						pGraphics.p_color(Element.r, Element.g, Element.b, 255);
						pGraphics.drawHorLineExt(c_oAscLineDrawingRule.Bottom, nFormY0, Element.x0, Element.x1, Element.w, -Element.w / 2, Element.w / 2);
						pGraphics.drawHorLineExt(c_oAscLineDrawingRule.Top, nFormY1, Element.x0, Element.x1, Element.w, -Element.w / 2, Element.w / 2);

						if (Element.Additional.BorderL)
							pGraphics.drawVerLine(c_oAscLineDrawingRule.Center, Element.x0, nFormY0, nFormY1, Element.w);

						if (Element.Additional.BorderR)
							pGraphics.drawVerLine(c_oAscLineDrawingRule.Center, Element.x1, nFormY0, nFormY1, Element.w);

						for (var nInterIndex = 0, nIntersCount = Element.Intermediate.length; nInterIndex < nIntersCount; ++nInterIndex)
						{
							pGraphics.drawVerLine(c_oAscLineDrawingRule.Center, Element.Intermediate[nInterIndex], nFormY0, nFormY1, Element.w);
						}
					}
					else
					{
						if (null === oCurForm || oCurForm !== Element.Additional.Form)
						{
							oCurForm = Element.Additional.Form;

							if (arrFormRectsLine.length > 0 && arrFormRects)
							{
								arrFormRects.push(arrFormRectsLine);
								arrFormRectsLine = [];
							}
							arrFormRects = [];
							arrFormAreas.push(arrFormRects);
							arrFormAreasColors.push(new AscWord.CDocumentColorA(Element.r, Element.g, Element.b, Element.a));
							formLineW.push(Element.w);
						}

						arrFormRectsLine.push({
							X : Element.x0,
							Y : nFormY0,
							W : Element.x1 - Element.x0,
							H : nFormY1 - nFormY0,
							Page : 0
						});
					}
					Element = aFormBorder.Get_NextForward();
				}

				if (arrFormRectsLine.length > 0)
					arrFormRects.push(arrFormRectsLine);
			}
		}
		
		PDSL.drawCustomMarks(pGraphics, Page.Y + Line.Y - Line.Metrics.TextAscent, Line.Metrics.TextDescent + Line.Metrics.TextAscent + Line.Metrics.LineGap, Page.Y + Line.Y);
		
		pGraphics.End_Command();
	}
	
	this.drawPolygons(pGraphics, arrRunReviewAreas, arrRunReviewAreasColors, runReviewLineW, 0);
	this.drawPolygons(pGraphics, arrFormAreas, arrFormAreasColors, formLineW, 0);
};
Paragraph.prototype.drawPolygons = function(graphics, areas, colors, lineWidth, shift)
{
	for (let i = 0, areaCount = areas.length; i < areaCount; ++i)
	{
		graphics.p_color(colors[i].r, colors[i].g, colors[i].b, colors[i].a);
		graphics.drawPolygonByRects(areas[i], lineWidth[i], shift);
	}
};
Paragraph.prototype.drawHorizontalBorder = function(graphics, curLine, border, lineAlign, y, isEmptyPara, X_left, X_right, leftMW, rightMW)
{
	let isRtl = this.isRtlDirection();
	let RGBA = border.Get_Color(this);
	graphics.p_color(RGBA.r, RGBA.g, RGBA.b, 255);
	graphics.SetBorder(border);

	graphics.Start_Command(AscFormat.DRAW_COMMAND_LINE, this.Lines[curLine], curLine, AscFormat.CLineStructure_DrawType_Borders);

	for (let curRange = 0, rangeCount = this.Lines[curLine].Ranges.length; curRange < rangeCount; ++curRange)
	{
		let lMW = 0;
		let rMW = 0;
		let x0 = this.Lines[curLine].Ranges[curRange].X;
		let x1 = this.Lines[curLine].Ranges[curRange].XEnd;

		if ((0 === curRange && isRtl) || (rangeCount - 1 === curRange && !isRtl))
		{
			x1  = X_right;
			rMW = rightMW;
		}

		if ((0 === curRange && !isRtl) || (rangeCount - 1 === curRange && isRtl))
		{
			x0  = X_left;
			lMW = leftMW;
		}

		if (!this.IsEmptyRange(curLine, curRange) || (isEmptyPara && 1 === rangeCount))
			graphics.drawHorLineExt(lineAlign, y, x0, x1, border.Size, lMW, rMW);
	}

	graphics.End_Command();
}
Paragraph.prototype.Internal_Draw_6 = function(CurPage, pGraphics, Pr)
{
	if (true !== this.Is_NeedDrawBorders())
		return;

	let paraPr = Pr.ParaPr;

	let leftInd  = paraPr.Ind.Left;
	let rightInd = paraPr.Ind.Right;
	let firstInd = paraPr.Ind.FirstLine;

	var bEmpty  = this.IsEmpty();

	let X_left  = this.Pages[CurPage].X + Math.min(leftInd, leftInd + firstInd);
	let X_right = this.Pages[CurPage].XLimit - rightInd;

	let isRtl = this.isRtlDirection();
	if (isRtl)
	{
		X_left  = this.Pages[CurPage].X + rightInd;
		X_right = this.Pages[CurPage].XLimit - Math.min(leftInd, leftInd + firstInd);
	}

	if (true === this.Is_LineDropCap())
		X_right = X_left + this.Get_LineDropCapWidth();

	if (paraPr.Brd.Left.Value === border_Single)
		X_left -= 0.5 + paraPr.Brd.Left.Space;
	else
		X_left -= 0.5;

	if (paraPr.Brd.Right.Value === border_Single)
		X_right += 0.5 + paraPr.Brd.Right.Space;
	else
		X_right += 0.5;

	let leftMW  = -( border_Single === paraPr.Brd.Left.Value ? paraPr.Brd.Left.Size : 0 );
	let rightMW = ( border_Single === paraPr.Brd.Right.Value ? paraPr.Brd.Right.Size : 0 );

	var bEmptyPagesWithBreakBefore = false;
	var bCurEmptyPageWithBreak     = false;
	var bEmptyPagesBefore          = true;
	var bEmptyPageCurrent          = true;

	for (var TempCurPage = 0; TempCurPage < CurPage; ++TempCurPage)
	{
		if (false === this.private_IsEmptyPageWithBreak(TempCurPage))
		{
			bEmptyPagesWithBreakBefore = false;
			break;
		}
		else
		{
			bEmptyPagesWithBreakBefore = true;
		}
	}
	bCurEmptyPageWithBreak = this.private_IsEmptyPageWithBreak(CurPage);

	for (var TempCurPage = 0; TempCurPage < CurPage; ++TempCurPage)
	{
		if (false === this.IsEmptyPage(TempCurPage))
		{
			bEmptyPagesBefore = false;
			break;
		}
	}
	bEmptyPageCurrent = this.IsEmptyPage(CurPage);

	var bDrawTop = false;
	if (border_Single === paraPr.Brd.Top.Value
		&& ((true === paraPr.Brd.First
		&& false === bCurEmptyPageWithBreak
		&& ((true === bEmptyPagesBefore
		&& true !== bEmptyPageCurrent)
		|| (true === bEmptyPagesWithBreakBefore
		&& false === bCurEmptyPageWithBreak)))
		|| (false === paraPr.Brd.First
		&& true === bEmptyPagesWithBreakBefore
		&& false === bCurEmptyPageWithBreak)))
	{
		bDrawTop = true;
	}

	var bDrawBetween = false;
	if (border_Single === paraPr.Brd.Between.Value
		&& false === bDrawTop
		&& false === bEmptyPageCurrent
		&& true === bEmptyPagesBefore
		&& false === paraPr.Brd.First)
	{
		bDrawBetween = true;
	}

	if (bDrawTop)
	{
		let y = this.Pages[CurPage].Y;

		if (this.private_CheckNeedBeforeSpacing(CurPage, this.Parent, this.GetAbsolutePage(CurPage), paraPr))
			y += paraPr.Spacing.Before;

		let startLine = this.Pages[CurPage].StartLine;
		this.drawHorizontalBorder(pGraphics, startLine, paraPr.Brd.Top, c_oAscLineDrawingRule.Top, y, bEmpty, X_left, X_right, leftMW, rightMW);
	}

	if (bDrawBetween)
	{
		let y = this.Pages[CurPage].Y + paraPr.Spacing.Before;
		let startLine = this.Pages[CurPage].StartLine;
		this.drawHorizontalBorder(pGraphics, startLine, paraPr.Brd.Between, c_oAscLineDrawingRule.Top, y, bEmpty, X_left, X_right, leftMW, rightMW);
	}

	var CurLine = this.Pages[CurPage].EndLine;
	var bEnd    = (this.Lines[CurLine].Info & paralineinfo_End ? true : false);

	var bDrawBottom = false;
	var NextEl      = this.GetNextDocumentElement();
	while (NextEl && NextEl.IsBlockLevelSdt())
	{
		NextEl = NextEl.GetElement(0);
	}

	if (border_Single === paraPr.Brd.Bottom.Value
		&& true === bEnd
		&& (true === paraPr.Brd.Last
			|| !NextEl
			|| !NextEl.IsParagraph()
			|| NextEl.private_IsEmptyPageWithBreak(0)))
	{
		bDrawBottom = true;
	}

	if (bDrawBottom)
	{
		let y, lineAlign;
		if (NextEl && NextEl.IsParagraph() && NextEl.IsStartFromNewPage())
		{
			y = this.Pages[CurPage].Y + this.Lines[CurLine].Y + this.Lines[CurLine].Metrics.Descent + this.Lines[CurLine].Metrics.LineGap;
			lineAlign = c_oAscLineDrawingRule.Top;
		}
		else
		{
			y = this.Pages[CurPage].Y + this.Lines[CurLine].Bottom - paraPr.Spacing.After;
			lineAlign = c_oAscLineDrawingRule.Bottom;
		}

		let endLine = this.Pages[CurPage].EndLine;
		this.drawHorizontalBorder(pGraphics, endLine, paraPr.Brd.Bottom, lineAlign, y, bEmpty, X_left, X_right, leftMW, rightMW);
	}
};
/**
 * Check whether this page of the paragraph is an empty page with a column or page break.
 */
Paragraph.prototype.private_IsEmptyPageWithBreak = function(CurPage)
{
	if (this.Pages.length <= 0 || !this.Pages[CurPage])
		return true;

	//if (true === this.IsEmptyPage(CurPage))
	//    return true;

	if (this.Pages[CurPage].EndLine !== this.Pages[CurPage].StartLine)
		return false;

	var Info = this.Lines[this.Pages[CurPage].EndLine].Info;
	return !!(Info & paralineinfo_Empty && Info & paralineinfo_BreakPage);
};
/**
 * Get the intersection of two rects
 * @param {CDocumentBounds} bounds1
 * @param {CDocumentBounds} bounds2
 * @returns {CDocumentBounds}
 */
Paragraph.prototype.private_IntersectBounds = function(bounds1, bounds2)
{
	let result = bounds1.Copy();
	if (result.Left < bounds2.Left)
		result.Left = bounds2.Left;

	if (result.Right > bounds2.Right)
		result.Right = bounds2.Right;

	if (result.Top < bounds2.Top)
		result.Top = bounds2.Top;

	if (result.Bottom > bounds2.Bottom)
		result.Bottom = bounds2.Bottom;

	return result;
};
/**
 * Function for drawing line numbering
 */
Paragraph.prototype.private_DrawLineNumber = function(X, Y, oContext, nLineNumber, Theme, ColorMap, nCurPage, nCurLine)
{
	var oLineNumInfo = this.LogicDocument.GetLineNumbersInfo();

	var oSectPr = this.Get_SectPr();

	var nStart    = oSectPr.GetLineNumbersStart() + 1;
	var nCountBy  = oSectPr.GetLineNumbersCountBy();
	var nDistance = oSectPr.GetLineNumbersDistance();
	var nRestart  = oSectPr.GetLineNumbersRestart();
	
	if (undefined === nCountBy || nCountBy <= 0)
		return;

	var _nLineNumber = this.LineNumbersInfo.StartNum + nStart + nCurLine; // nStart - 1 + nCurLine + 1

	if (Asc.c_oAscLineNumberRestartType.NewPage === nRestart && nCurPage > 0)
	{
		var nLinesCount = 0;
		var nPageAbs = this.GetAbsolutePage(nCurPage);

		var _nCurLine = nCurLine - this.Pages[nCurPage].StartLine;

		while (nCurPage > 0)
		{
			nCurPage--;

			if (nPageAbs !== this.GetAbsolutePage(nCurPage))
				break;

			nLinesCount += this.Pages[nCurPage].EndLine - this.Pages[nCurPage].StartLine + 1;

			if (0 === nCurPage)
				nLinesCount += this.LineNumbersInfo.StartNum;
		}

		_nLineNumber = nLinesCount + nStart + _nCurLine;  // nStart - 1 + nCurLine + 1
	}

	if (nCountBy > 1 && 0 !== _nLineNumber % nCountBy)
		return;

	var nLineNumDistance = undefined === nDistance ? (this.ColumnsCount > 1 ? AscCommon.TwipsToMM(180) : AscCommon.TwipsToMM(360)) : AscCommon.TwipsToMM(nDistance);
	var sLineNum         = "" + _nLineNumber;

	var oTextPr    = oLineNumInfo.GetTextPr();
	var arrDigitsW = oLineNumInfo.GetWidths();

	var nLineNumSumW = 0;
	for (var nPos = 0, nCount = sLineNum.length; nPos < nCount; ++nPos)
	{
		var nDigit = Math.min(9, Math.max(0, sLineNum.charCodeAt(nPos) - 0x0030));
		nLineNumSumW += arrDigitsW[nDigit];
	}

	X -= nLineNumDistance + nLineNumSumW;

	if (oTextPr.Unifill)
	{
		oTextPr.Unifill.check(Theme, ColorMap);
		var RGBA = oTextPr.Unifill.getRGBAColor();
		oContext.b_color1(RGBA.R, RGBA.G, RGBA.B, RGBA.A);
		oContext.p_color(RGBA.R, RGBA.G, RGBA.B, RGBA.A);
	}
	else
	{
		oContext.b_color1(oTextPr.Color.r, oTextPr.Color.g, oTextPr.Color.b, 255);
		oContext.p_color(oTextPr.Color.r, oTextPr.Color.g, oTextPr.Color.b, 255);
	}

	if (oTextPr.Underline && this.Lines[nCurLine])
	{
		var nLineW      = (oTextPr.FontSize / 18) * g_dKoef_pt_to_mm;
		var nUnderlineY = Y + this.Lines[nCurLine].Metrics.TextDescent * 0.4;

		if (oTextPr.VertAlign === AscCommon.vertalign_SubScript)
			nUnderlineY -= AscCommon.vaKSub * oTextPr.FontSize * g_dKoef_pt_to_mm;

		oContext.drawHorLine(0, nUnderlineY, X, X + nLineNumSumW, nLineW);
	}

	if (oTextPr.DStrikeout || oTextPr.Strikeout)
	{
		var nLineW      = (oTextPr.FontSize / 18) * g_dKoef_pt_to_mm;
		var nStrikeoutY = Y;

		switch (oTextPr.VertAlign)
		{
			case AscCommon.vertalign_Baseline   :
			{
				nStrikeoutY += -oTextPr.FontSize * g_dKoef_pt_to_mm * 0.27;
				break;
			}
			case AscCommon.vertalign_SubScript  :
			{
				nStrikeoutY += -oTextPr.FontSize * AscCommon.vaKSize * g_dKoef_pt_to_mm * 0.27 - AscCommon.vaKSub * oTextPr.FontSize * g_dKoef_pt_to_mm;
				break;
			}
			case AscCommon.vertalign_SuperScript:
			{
				nStrikeoutY += -oTextPr.FontSize * AscCommon.vaKSize * g_dKoef_pt_to_mm * 0.27 - AscCommon.vaKSuper * oTextPr.FontSize * g_dKoef_pt_to_mm;
				break;
			}
		}

		if (oTextPr.DStrikeout)
			oContext.drawHorLine2(c_oAscLineDrawingRule.Top, nStrikeoutY, X, X + nLineNumSumW, nLineW);
		else
			oContext.drawHorLine(c_oAscLineDrawingRule.Top, nStrikeoutY, X, X + nLineNumSumW, nLineW);
	}

	var nFontKoef = 1;
	if (oTextPr.VertAlign !== AscCommon.vertalign_Baseline)
		nFontKoef = AscCommon.vaKSize;

	oContext.SetTextPr(oTextPr, Theme);
	oContext.SetFontSlot(AscWord.fontslot_ASCII, nFontKoef);

	if (oTextPr.VertAlign === AscCommon.vertalign_SubScript)
		Y -= AscCommon.vaKSub * oTextPr.FontSize * g_dKoef_pt_to_mm;
	else if (oTextPr.VertAlign === AscCommon.vertalign_SuperScript)
		Y -= AscCommon.vaKSuper * oTextPr.FontSize * g_dKoef_pt_to_mm;

	for (var nPos = 0, nCount = sLineNum.length; nPos < nCount; ++nPos)
	{
		oContext.FillTextCode(X, Y, sLineNum.charCodeAt(nPos));
		X += arrDigitsW[Math.min(9, Math.max(0, sLineNum.charCodeAt(nPos) - 0x0030))];
	}
};
Paragraph.prototype.Is_NeedDrawBorders = function()
{
	if (true === this.IsEmpty() && undefined !== this.SectPr)
		return false;

	return true;
};
Paragraph.prototype.ReDraw = function()
{
	this.Parent.OnContentReDraw(this.GetAbsolutePage(0), this.GetAbsolutePage(this.Pages.length - 1));
};
Paragraph.prototype.Shift = function(CurPage, Dx, Dy)
{
	if (!this.IsRecalculated())
		return;

	if (0 === CurPage)
	{
		this.X += Dx;
		this.Y += Dy;
		this.XLimit += Dx;
		this.YLimit += Dy;

		this.X_ColumnStart += Dx;
		this.X_ColumnEnd += Dx;
	}

	this.Pages[CurPage].Shift(Dx, Dy);

	var StartLine = this.Pages[CurPage].StartLine;
	var EndLine   = this.Pages[CurPage].EndLine;

	for (var CurLine = StartLine; CurLine <= EndLine; CurLine++)
		this.Lines[CurLine].Shift(Dx, Dy);

	// Go through all the pictures on this page and update the coordinates
	for (var CurLine = StartLine; CurLine <= EndLine; CurLine++)
	{
		var Line        = this.Lines[CurLine];
		var RangesCount = Line.Ranges.length;

		for (var CurRange = 0; CurRange < RangesCount; CurRange++)
		{
			var Range    = Line.Ranges[CurRange];
			var StartPos = Range.StartPos;
			var EndPos   = Range.EndPos;

			for (var Pos = StartPos; Pos <= EndPos; Pos++)
			{
				var Item = this.Content[Pos];
				Item.Shift_Range(Dx, Dy, CurLine, CurRange, CurPage);
			}
		}
	}
};
/**
 * Delete the paragraph elements
 * @param nCount - number of elements to delete, > 0 delete the elements after the cursor, < 0 delete the elements before the cursor
 * @param isRemoveWholeElement {boolean} true: delete the elements entirely, false - Delete the content of the elements (if needed the content is replaced by a PlaceHolder)
 * @param bRemoveOnlySelection
 * @param bOnAddText - the deletion happens on adding text
 * @param isWord - deletion by words (works only when there is no selection)
 * @returns {boolean} If false is returned, it means nothing can be deleted in the given direction
 */
Paragraph.prototype.Remove = function(nCount, isRemoveWholeElement, bRemoveOnlySelection, bOnAddText, isWord)
{
	var Direction = nCount;
	var Result    = true;

	if (true === this.Selection.Use)
	{
		var StartPos = this.Selection.StartPos;
		var EndPos   = this.Selection.EndPos;

		if (StartPos > EndPos)
		{
			var Temp = StartPos;
			StartPos = EndPos;
			EndPos   = Temp;
		}

		// Right away check whether ParaEnd of the last element is in the selection
		if (EndPos === this.Content.length - 1 && true === this.Content[EndPos].Selection_CheckParaEnd())
		{
			Result = false;

			// If there was a section end in this paragraph, then delete it
			this.Set_SectionPr(undefined);
		}

		if (StartPos === EndPos)
		{
			if (this.Content[StartPos].IsSolid())
			{
				this.RemoveFromContent(StartPos, 1);
				if (this.Content.length <= 1)
				{
					this.AddToContent(0, new ParaRun(this, false));
					this.CurPos.ContentPos = 0;
				}
				else if (StartPos > 0)
				{
					this.CurPos.ContentPos = StartPos - 1;
					this.Content[StartPos - 1].MoveCursorToEndPos();
				}
				else
				{
					this.CurPos.ContentPos = StartPos;
					this.Content[StartPos].MoveCursorToStartPos();
				}
				this.Correct_ContentPos2();
			}
			else
			{
				let oldElement = this.Content[StartPos];
				this.Content[StartPos].Remove(nCount, bOnAddText);
				
				var isRemoveOnDrag = this.LogicDocument ? this.LogicDocument.DragAndDropAction : false;
				
				if (StartPos < this.Content.length && oldElement === this.Content[StartPos])
				{
					// TODO: Once we get rid of para_End, rework here
					// We do not delete the last 2 elements (one for para_End, the other for everything else)
					// An empty content control deletes itself inside the Remove function
					if (StartPos < this.Content.length - 2
						&& true === this.Content[StartPos].Is_Empty()
						&& true !== this.Content[StartPos].Is_CheckingNearestPos()
						&& !(this.Content[StartPos] instanceof AscWord.CInlineLevelSdt)
						&& (!bOnAddText || isRemoveOnDrag))
					{
						if (this.Selection.StartPos === this.Selection.EndPos)
							this.Selection.Use = false;
						
						this.Internal_Content_Remove(StartPos);
						
						// Fix the content after deletion
						if (!bOnAddText
							&& !this.Content[StartPos].IsCursorPlaceable()
							&& (0 === StartPos || !this.Content[StartPos - 1].IsCursorPlaceable()))
						{
							this.AddToContent(StartPos, new AscWord.Run());
						}
						
						this.CurPos.ContentPos = StartPos;
						this.Content[StartPos].MoveCursorToStartPos();
						this.Correct_ContentPos2();
					}
					else
					{
						this.CurPos.ContentPos = StartPos;
					}
				}
				else
				{
					// If the element was deleted or moved, we rely on the shift of the selection position
					this.CurPos.ContentPos = this.Selection.StartPos;
				}
				
				if (this.LogicDocument
					&& true === this.LogicDocument.IsTrackRevisions()
					&& this.Content[this.CurPos.ContentPos].IsSelectionUse()
					&& !this.GetPlaceHolderObject())
				{
					// TODO: We use these functions to reset the selection; ideally separate methods should be made for
					//       this
					if (Direction < 0)
						this.MoveCursorLeft(false, false);
					else
						this.MoveCursorRight(false, false);
				}
			}
		}
		else
		{
			// We delete comments later, separately, so that the selection marks do not get mixed up
			var CommentsToDelete = {};
			for (var Pos = StartPos; Pos <= EndPos; Pos++)
			{
				var Item = this.Content[Pos];
				if (para_Comment === Item.Type)
					CommentsToDelete[Item.CommentId] = true;
			}

			this.DeleteCommentOnRemove = false;

			var isStartDeleted = false;
			var isEndDeleted   = false;

			if (this.Content[EndPos].IsSolid())
			{
				this.RemoveFromContent(EndPos, 1);
				isEndDeleted = true;

				if (this.Content.length <= 1)
				{
					this.AddToContent(0, new ParaRun(this, false));
					this.CurPos.ContentPos = 0;
				}
				else if (EndPos > 0)
				{
					this.CurPos.ContentPos = StartPos - 1;
					this.Content[EndPos - 1].MoveCursorToEndPos();
				}
				else
				{
					this.CurPos.ContentPos = EndPos;
					this.Content[EndPos].MoveCursorToStartPos();
				}
				this.Correct_ContentPos2();
			}
			else
			{
				this.Content[EndPos].Remove(nCount, bOnAddText);

				// TODO: Once we get rid of para_End, rework here
				// We do not delete the last 2 elements (one for para_End, the other for everything else)
				if (EndPos < this.Content.length - 2 && true === this.Content[EndPos].Is_Empty() && true !== this.Content[EndPos].Is_CheckingNearestPos())
				{
					this.RemoveFromContent(EndPos, 1);
					isEndDeleted = true;

					this.CurPos.ContentPos = EndPos;
					this.Content[EndPos].MoveCursorToStartPos();
				}
			}

			if (this.LogicDocument && true === this.LogicDocument.IsTrackRevisions())
			{
				for (var Pos = EndPos - 1; Pos >= StartPos + 1; Pos--)
				{
					if (para_Run === this.Content[Pos].Type)
					{
						if (para_Run == this.Content[Pos].Type && this.Content[Pos].CanDeleteInReviewMode())
							this.RemoveFromContent(Pos, 1);
						else
							this.Content[Pos].SetReviewType(reviewtype_Remove, true);
					}
					else
					{
						this.Content[Pos].Remove(nCount, bOnAddText);
						if (this.Content[Pos].IsEmpty())
							this.RemoveFromContent(Pos, 1);
					}
				}
			}
			else
			{
				this.RemoveFromContent(StartPos + 1, EndPos - StartPos - 1);
			}

			var isFootEndnoteRefRun = (para_Run === this.Content[StartPos].Type && this.Content[StartPos].IsFootEndnoteReferenceRun());


			if (this.Content[StartPos].IsSolid())
			{
				this.RemoveFromContent(StartPos, 1);
				isStartDeleted = true;

				if (this.Content.length <= 1)
				{
					this.AddToContent(0, new ParaRun(this, false));
					this.CurPos.ContentPos = 0;
				}
			}
			else
			{
				this.Content[StartPos].Remove(nCount, bOnAddText);

				// We always keep a Run with ParaEnd and a Run for text input
				if (StartPos <= this.Content.length - 2
					&& this.Content.length > 2
					&& true === this.Content[StartPos].Is_Empty()
					&& true !== this.Content[StartPos].Is_CheckingNearestPos()
					&& ((nCount > -1 && true !== bOnAddText) || para_Run !== this.Content[StartPos].Type))
				{
					this.RemoveFromContent(StartPos, 1);
					isStartDeleted = true;
				}
				else if (isFootEndnoteRefRun)
				{
					this.Content[StartPos].SetRStyle(undefined);
				}
			}
			
			if (this.LogicDocument && true === this.LogicDocument.IsTrackRevisions() && this.IsSelectionUse())
			{
				let _startPos = this.Selection.StartPos < this.Selection.EndPos ? this.Selection.StartPos : this.Selection.EndPos;
				let _endPos   = this.Selection.StartPos < this.Selection.EndPos ? this.Selection.EndPos : this.Selection.StartPos;
				
				// TODO: We use these functions to reset the selection; ideally separate methods should be made for this
				if (Direction < 0)
				{
					if (this.Content[_startPos].IsSelectionUse())
						this.MoveCursorLeft(false, false);
					else
						this.RemoveSelection();
				}
				else
				{
					if (this.Content[_endPos].IsSelectionUse())
						this.MoveCursorRight(false, false);
					else
						this.RemoveSelection();
				}
			}
			
			if (isStartDeleted && isEndDeleted)
				this.Selection.Use = false;
			
			// Fix the content after deletion
			if (!bOnAddText
				&& !this.Content[StartPos].IsCursorPlaceable()
				&& (0 === StartPos || !this.Content[StartPos - 1].IsCursorPlaceable()))
			{
				this.AddToContent(StartPos, new AscWord.Run());
			}
			
			if (nCount > -1 && true !== bOnAddText)
			{
				this.Correct_ContentPos2();
			}
			else
			{
				this.CurPos.ContentPos  = StartPos;
				this.Selection.StartPos = StartPos;
				this.Selection.EndPos   = StartPos;

				if (!this.Content[StartPos] || !this.Content[StartPos].IsCursorPlaceable())
					this.Correct_ContentPos2();
			}

			this.DeleteCommentOnRemove = true;

			if(this.LogicDocument)
			{
				for (var CommentId in CommentsToDelete)
				{
					this.LogicDocument.RemoveComment(CommentId, true, false);
				}
			}
		}

		if (true !== this.Content[this.CurPos.ContentPos].IsSelectionUse())
		{
			this.RemoveSelection();
		}
		else
		{
			this.Selection.Use      = true;
			this.Selection.Start    = false;
			this.Selection.Flag     = selectionflag_Common;
			this.Selection.StartPos = this.CurPos.ContentPos;
			this.Selection.EndPos   = this.CurPos.ContentPos;

			this.Document_SetThisElementCurrent(false);

			return true;
		}
	}
	else
	{
		if (isWord)
		{
			var oStartPos  = this.Get_ParaContentPos(false, false, false);
			var oSearchPos = new CParagraphSearchPos();

			if (nCount > 0)
				this.Get_WordEndPos(oSearchPos, oStartPos);
			else
				this.Get_WordStartPos(oSearchPos, oStartPos);

			if (oSearchPos.Found && 0 !== oSearchPos.Pos.Compare(oStartPos))
			{
				this.StartSelectionFromCurPos();
				this.SetSelectionContentPos(oStartPos, oSearchPos.Pos);
				this.Remove(1, false, false, false, false);
				this.RemoveSelection();
				return true;
			}
		}

		var ContentPos = this.CurPos.ContentPos;
		while (false === this.Content[ContentPos].Remove(Direction, bOnAddText))
		{
			if (Direction < 0)
				ContentPos--;
			else
				ContentPos++;

			if (ContentPos < 0 || ContentPos >= this.Content.length)
				break;

			if (Direction < 0)
				this.Content[ContentPos].MoveCursorToEndPos(false);
			else
				this.Content[ContentPos].MoveCursorToStartPos();
			
			// If a selection appeared after moving to the next element, then we stop the deletion,
			// so that the user sees what he is deleting
			if (this.Content[ContentPos].IsSelectionUse())
			{
				Result = true;
				break;
			}
		}

		if (ContentPos < 0 || ContentPos >= this.Content.length)
			Result = false;
		else
		{
			if (true === this.Content[ContentPos].IsSelectionUse())
			{
				this.Selection.Use      = true;
				this.Selection.Start    = false;
				this.Selection.Flag     = selectionflag_Common;

				// TODO: This is bad code, the selection should be set as a whole inside the classes
				//       we need to look at why this was done

				//this.Selection.StartPos = ContentPos;
				//this.Selection.EndPos   = ContentPos;
				//this.Correct_Content(ContentPos, ContentPos);
				//this.Document_SetThisElementCurrent(false);
				return true;
			}

			// TODO: In track changes mode elements are not deleted, and the position changes right in the runs
			//       Perhaps the approach to setting the position in this function should be reconsidered, so as
			//       not to make such stubs
			let logicDocument = this.GetLogicDocument();
			if (!logicDocument || !logicDocument.IsTrackRevisions())
			{
				// TODO: Once we get rid of para_End, rework here
				// We do not delete the last 2 elements (one for para_End, the other for everything else)
				
				if (logicDocument
					&& logicDocument.IsDocumentEditor()
					&& this.Content[ContentPos].IsMath()
					&& this.Content[ContentPos].IsEmpty())
				{
					this.RemoveFromContent(ContentPos, 1);
					
					this.CurPos.ContentPos = ContentPos;
					this.Content[ContentPos].MoveCursorToStartPos();
					this.Correct_ContentPos2();
					
					let contentControl = this.AddContentControl(c_oAscSdtLevelType.Inline);
					if (contentControl)
					{
						contentControl.ApplyContentControlEquationPr();
						contentControl.SelectContentControl();
					}
				}
				else if (ContentPos < this.Content.length - 2 && this.Content[ContentPos].IsEmpty())
				{
					this.Internal_Content_Remove(ContentPos);

					this.CurPos.ContentPos = ContentPos;
					this.Content[ContentPos].MoveCursorToStartPos();
					this.Correct_ContentPos2();
				}
				else
				{
					this.CurPos.ContentPos = ContentPos;
				}
			}
		}

		this.Correct_Content(ContentPos, ContentPos);

		if (Direction < 0 && false === Result)
		{
			// We are standing at the beginning of the paragraph and trying to delete an element to the left. We act as follows:
			// 1. If we have a paragraph with numbering.
			//    1.1 If the numbering is of level zero, then we delete the numbering, but keep
			//        the indent values, as is done in Word. (We work with numbering in
			//        presentations similarly)
			//    1.2 If the numbering is not of level zero, then we decrease the level.
			// 2. If we have a non-zero first line indent, then:
			//    2.1 If it is positive, we make it zero.
			//    2.2 If it is negative, we shift the left indent by the value of the first line indent,
			//        and make the first line indent itself zero.
			// 3. If we have a non-zero left indent, we make it zero
			// 4. If none of the above happens, then we tell the parent class that the deletion
			//    was not performed.

			Result = true;

			var Pr = this.Get_CompiledPr2(false).ParaPr;
			if (undefined != this.GetNumPr())
			{
				var NumPr = this.GetNumPr();

				if (0 === NumPr.Lvl)
				{
					this.RemoveNumPr();
					this.Set_Ind({FirstLine : 0, Left : Math.max(Pr.Ind.Left, Pr.Ind.Left + Pr.Ind.FirstLine)}, false);
				}
				else
				{
					this.IndDecNumberingLevel(false);
				}
			}
			else if (!this.PresentationPr.Bullet.IsNone())
			{
				this.Remove_PresentationNumbering();
			}
			else if(this.bFromDocument)
			{
				if (Asc.editor.isPdfEditor()) {
					return Result;
				}
				
             	if (align_Right === Pr.Jc)
                {
                    this.Set_Align(align_Center);
                }
                else if (align_Center === Pr.Jc)
                {
                    this.Set_Align(align_Left);
                }
                else if (Math.abs(Pr.Ind.FirstLine) > 0.001)
                {
                    if (Pr.Ind.FirstLine > 0)
                        this.Set_Ind({FirstLine : 0}, false);
                    else
                        this.Set_Ind({Left : Pr.Ind.Left + Pr.Ind.FirstLine, FirstLine : 0}, false);
                }
                else if (Math.abs(Pr.Ind.Left) > 0.001)
                {
                    this.Set_Ind({Left : 0}, false);
                }
                else
				{
                    Result = false;
				}
			}
			else
			{
                Result = false;
			}
		}
	}

	return Result;
};
Paragraph.prototype.RemoveParaEnd = function()
{
	var ContentLen = this.Content.length;
	for (var CurPos = ContentLen - 1; CurPos >= 0; CurPos--)
	{
		var Element = this.Content[CurPos];

		// We assume that para_End lies only in a run that lies only at the very top level
		if (para_Run === Element.Type && true === Element.RemoveParaEnd())
			return;
	}
};
/**
 * TODO: This function needs to be got rid of
 * Look for the first element when scanning forward
 */
Paragraph.prototype.Internal_FindForward = function(CurPos, arrId)
{
	var LetterPos = CurPos;
	var bFound    = false;
	var Type      = para_Unknown;

	if (CurPos < 0 || CurPos >= this.Content.length)
		return {Found : false};

	while (!bFound)
	{
		Type = this.Content[LetterPos].Type;

		for (var Id = 0; Id < arrId.length; Id++)
		{
			if (arrId[Id] == Type)
			{
				bFound = true;
				break;
			}
		}

		if (bFound)
			break;

		LetterPos++;
		if (LetterPos > this.Content.length - 1)
			break;
	}

	return {LetterPos : LetterPos, Found : bFound, Type : Type};
};
/**
 * TODO: This function needs to be got rid of
 * Look for the first element when scanning backward
 *
 */
Paragraph.prototype.Internal_FindBackward = function(CurPos, arrId)
{
	var LetterPos = CurPos;
	var bFound    = false;
	var Type      = para_Unknown;

	if (CurPos < 0 || CurPos >= this.Content.length)
		return {Found : false};

	while (!bFound)
	{
		Type = this.Content[LetterPos].Type;
		for (var Id = 0; Id < arrId.length; Id++)
		{
			if (arrId[Id] == Type)
			{
				bFound = true;
				break;
			}
		}

		if (bFound)
			break;

		LetterPos--;
		if (LetterPos < 0)
			break;
	}

	return {LetterPos : LetterPos, Found : bFound, Type : Type};
};
Paragraph.prototype.Get_TextPr = function(_ContentPos)
{
	var ContentPos = ( undefined === _ContentPos ? this.Get_ParaContentPos(false, false) : _ContentPos );

	var CurPos = ContentPos.Get(0);

	return this.Content[CurPos].Get_TextPr(ContentPos, 1);
};
Paragraph.prototype.Internal_CalculateTextPr = function(LetterPos, StartPr)
{
	var Pr;
	if ("undefined" != typeof(StartPr))
	{
		Pr             = this.Get_CompiledPr();
		StartPr.ParaPr = Pr.ParaPr;
		StartPr.TextPr = Pr.TextPr;
	}
	else
	{
		Pr = this.Get_CompiledPr2(false);
	}

	// Set the initial text settings of this paragraph
	var TextPr = Pr.TextPr.Copy();

	// Look for the nearest TextPr
	if (LetterPos < 0)
		return TextPr;

	// Look for previous records with a change of text properties
	var Pos = this.Internal_FindBackward(LetterPos, [para_TextPr]);

	if (true === Pos.Found)
	{
		var CurTextPr = this.Content[Pos.LetterPos].Value;

		// Copy the settings from the character style
		if (undefined != CurTextPr.RStyle)
		{
			var Styles      = this.Parent.Get_Styles();
			var StyleTextPr = Styles.Get_Pr(CurTextPr.RStyle, styletype_Character).TextPr;
			TextPr.Merge(StyleTextPr);
		}

		// Copy the direct settings
		TextPr.Merge(CurTextPr);
	}

	// TODO: For now we always return the font lying in Ascii, in the future this will need to be reworked
	if (undefined !== TextPr.RFonts && null !== TextPr.RFonts)
	{
		TextPr.ReplaceThemeFonts(this.GetTheme().themeElements.fontScheme);

		if (!TextPr.FontFamily)
			TextPr.FontFamily = {Name : "", Index : -1};

		TextPr.FontFamily.Name  = TextPr.RFonts.Ascii.Name;
		TextPr.FontFamily.Index = TextPr.RFonts.Ascii.Index;
	}

	return TextPr;
};
Paragraph.prototype.Internal_GetLang = function(LetterPos)
{
	var Lang = this.Get_CompiledPr2(false).TextPr.Lang.Copy();

	// Look for the nearest TextPr
	if (LetterPos < 0)
		return Lang;

	// Look for previous records with a change of text properties
	var Pos = this.Internal_FindBackward(LetterPos, [para_TextPr]);

	if (true === Pos.Found)
	{
		var CurTextPr = this.Content[Pos.LetterPos].Value;

		// Copy the settings from the character style
		if (undefined != CurTextPr.RStyle)
		{
			var Styles      = this.Parent.Get_Styles();
			var StyleTextPr = Styles.Get_Pr(CurTextPr.RStyle, styletype_Character).TextPr;
			Lang.Merge(StyleTextPr.Lang);
		}

		// Copy the direct settings
		Lang.Merge(CurTextPr.Lang);
	}

	return Lang;
};
Paragraph.prototype.Internal_GetTextPr = function(LetterPos)
{
	var TextPr = new CTextPr();

	// Look for the nearest TextPr
	if (LetterPos < 0)
		return TextPr;

	// Look for previous records with a change of text properties
	var Pos = this.Internal_FindBackward(LetterPos, [para_TextPr]);

	if (true === Pos.Found)
	{
		var CurTextPr = this.Content[Pos.LetterPos].Value;
		TextPr.Merge(CurTextPr);
	}
	// If nothing was found, then TextPr will be empty, which is also fine

	return TextPr;
};
/**
 * Add a new element to the paragraph content (at the current position)
 */
Paragraph.prototype.Add = function(Item)
{
	if (Item.SetParent)
		Item.SetParent(this);

	if (Item.SetParagraph)
		Item.SetParagraph(this);
	
	let itemType = Item.GetType();
	if ((para_Text === itemType || para_Space === itemType) && this.IsCurrentPosInComplexFieldCode())
		Item = new ParaInstrText(Item.GetCodePoint());
	
	switch (Item.Get_Type())
	{
		case para_Text:
		case para_Space:
		case para_InstrText:
		case para_PageNum:
		case para_Tab:
		case para_Drawing:
		case para_NewLine:
		case para_FootnoteReference:
		case para_FootnoteRef:
		case para_EndnoteReference:
		case para_EndnoteRef:
		case para_Separator:
		case para_ContinuationSeparator:
		default:
		{
			
			// Elements of this type are added into the inner element
			this.Content[this.CurPos.ContentPos].Add(Item);

			break;
		}
		case para_TextPr:
		{
			var TextPr = Item.Value;

			if (undefined != TextPr.FontFamily)
			{
				var FName  = TextPr.FontFamily.Name;
				var FIndex = TextPr.FontFamily.Index;

				TextPr.RFonts          = new CRFonts();
				TextPr.RFonts.Ascii    = {Name : FName, Index : FIndex};
				TextPr.RFonts.EastAsia = {Name : FName, Index : FIndex};
				TextPr.RFonts.HAnsi    = {Name : FName, Index : FIndex};
				TextPr.RFonts.CS       = {Name : FName, Index : FIndex};
			}
			
			if (TextPr.Lang && !TextPr.Lang.IsEmpty())
				this.RecalcInfo.NeedSpellCheck();

			if (true === this.ApplyToAll)
			{
				// Apply the settings to all elements of the paragraph
				var ContentLen = this.Content.length;

				for (var CurPos = 0; CurPos < ContentLen; CurPos++)
				{
					this.Content[CurPos].Apply_TextPr(TextPr, undefined, true);
				}

				// Set the settings for the paragraph mark
				this.TextPr.Apply_TextPr(TextPr);
			}
			else
			{
				if (true === this.Selection.Use)
				{
					this.Apply_TextPr(TextPr);
				}
				else
				{
					var CurParaPos = this.Get_ParaContentPos(false, false);

					// First look at the element to the left and to the right (current)
					var SearchLPos = new CParagraphSearchPos();
					this.Get_LeftPos(SearchLPos, CurParaPos);

					var RItem = this.Get_RunElementByPos(CurParaPos);
					var LItem = ( false === SearchLPos.Found ? null : this.Get_RunElementByPos(SearchLPos.Pos) );

					// 1. If we are at the end of the paragraph, then we apply the given setting to the paragraph mark
					//    and add an empty run with the given settings.
					// 2. If we are in the middle of a word (a text element on both the right and the left, and both are not
					//    punctuation), then we change the settings for this word.
					// 3. In all other cases we insert an empty run with the given settings and move the cursor
					//    into this run, so that on subsequent typing the text is drawn with the needed settings.

					if (null === RItem || para_End === RItem.Type)
					{
						this.Apply_TextPr(TextPr);

						// If the paragraph has numbering, then we do not apply the style to the paragraph end character
						if (undefined === this.GetNumPr())
							this.TextPr.Apply_TextPr(TextPr);
					}
					else if (null !== RItem && null !== LItem && para_Text === RItem.Type && para_Text === LItem.Type && false === RItem.IsPunctuation() && false === LItem.IsPunctuation())
					{
						var arrParaPos = [this.GetContentPosition(false)];
						this.TrackContentPositions(arrParaPos);

						var SearchSPos = new CParagraphSearchPos();
						var SearchEPos = new CParagraphSearchPos();

						this.Get_WordStartPos(SearchSPos, CurParaPos);
						this.Get_WordEndPos(SearchEPos, CurParaPos);

						// This must not happen, since we have already checked that there is definitely text both on the right and on the left
						if (true !== SearchSPos.Found || true !== SearchEPos.Found)
							return;

						// Temporarily set the selection from the beginning to the end of the word
						this.Selection.Use = true;
						this.Set_SelectionContentPos(SearchSPos.Pos, SearchEPos.Pos);

						this.Apply_TextPr(TextPr);

						// Remove the selection
						this.RemoveSelection();

						this.RefreshContentPositions(arrParaPos);
						this.SetContentPosition(arrParaPos[0], 0, 0);
					}
					else
					{
						this.Apply_TextPr(TextPr);
					}
				}
			}

			break;
		}
		case para_Math:
		{
			var ContentPos = this.Get_ParaContentPos(false, false);
			var CurPos     = ContentPos.Get(0);

			// A run splits the formula into parts, while into the other elements the formula is added as a whole.
			if (para_Run === this.Content[CurPos].Type)
			{
				// Split the current element (the right part is returned)
				var NewElement = this.Content[CurPos].Split(ContentPos, 1);

				if (null !== NewElement)
					this.AddToContent(CurPos + 1, NewElement);

				let paraMath = null;
				if (Item instanceof ParaMath)
				{
					paraMath = Item;
				}
				else if (Item instanceof AscCommonWord.MathMenu)
				{
					let textPr = Item.GetTextPr();
					paraMath = new ParaMath();
					paraMath.Root.Load_FromMenu(Item.Menu, this, textPr.Copy(), Item.GetText());
					paraMath.Root.Correct_Content(true);
					paraMath.ApplyTextPr(textPr.Copy(), undefined, true);
				}

				if (paraMath)
				{
					this.AddToContent(CurPos + 1, paraMath);
					this.CurPos.ContentPos = CurPos + 1;
					this.Content[this.CurPos.ContentPos].MoveCursorToEndPos(false);

				}
			}
			else
			{
				this.Content[CurPos].Add(Item);
			}

			break;
		}
		case para_Field:
		case para_InlineLevelSdt:
		case para_Hyperlink:
		{
			var ContentPos = this.Get_ParaContentPos(false, false);
			var CurPos     = ContentPos.Get(0);

			// A field splits the formula and the run into parts, into the other elements it is added as a whole.
			if (para_Run === this.Content[CurPos].Type || para_Math === this.Content[CurPos].Type)
			{
				// Split the current element (the right part is returned)
				var NewElement = this.Content[CurPos].Split(ContentPos, 1);

				if (null !== NewElement)
					this.Internal_Content_Add(CurPos + 1, NewElement);

				this.Internal_Content_Add(CurPos + 1, Item);

				// Move to the beginning of the next element
				this.CurPos.ContentPos = CurPos + 2;
				this.Content[this.CurPos.ContentPos].MoveCursorToStartPos(false);
			}
			else
			{
				this.Content[CurPos].Add(Item);
			}

			break;
		}
		case para_Run :
		{
			var ContentPos = this.Get_ParaContentPos(false, false);
			var CurPos     = ContentPos.Get(0);

			var CurItem = this.Content[CurPos];

			switch (CurItem.Type)
			{
				case para_Run :
				{
					var NewRun = CurItem.Split(ContentPos, 1);

					this.Internal_Content_Add(CurPos + 1, Item);
					this.Internal_Content_Add(CurPos + 2, NewRun);
					this.CurPos.ContentPos = CurPos + 1;
					break;
				}

				case para_Math:
				case para_Hyperlink:
				case para_InlineLevelSdt:
				{
					CurItem.Add(Item);
					break;
				}

				default:
				{
					this.Internal_Content_Add(CurPos + 1, Item);
					this.CurPos.ContentPos = CurPos + 1;
					break;
				}
			}

			Item.MoveCursorToEndPos(false);

			break;
		}
	}
};
/**
 * This function is called when it is already definitely known that either the selection starts from the beginning of the paragraph, or we
 * have the cursor at the beginning of the paragraph
 * @param bShift
 */
Paragraph.prototype.Add_Tab = function(bShift)
{
	var NumPr = this.GetNumPr();

	if (undefined !== this.GetNumPr())
	{
		this.Shift_NumberingLvl(bShift);
	}
	else if (true === this.IsSelectionUse())
	{
		this.IncreaseDecreaseIndent(!bShift);
	}
	else
	{
		var ParaPr = this.Get_CompiledPr2(false).ParaPr;

		var nDefaultTabStop = AscCommonWord.Default_Tab_Stop;
		if (nDefaultTabStop < 0.001)
			return;

		var LD_PageFields = this.LogicDocument.Get_PageFields(this.GetAbsolutePage(0), this.Parent && this.Parent.IsHdrFtr());

		var nLeft  = ParaPr.Ind.Left;
		var nFirst = ParaPr.Ind.FirstLine;
		if (true != bShift)
		{
			if (nFirst < -0.001)
			{
				if (nLeft < -0.001)
				{
					this.Set_Ind({FirstLine : 0}, false);
				}
				else if (nLeft + nFirst < -0.001)
				{
					this.Set_Ind({FirstLine : -nLeft}, false);
				}
				else
				{
					var nNewPos = ((((nFirst + nLeft) / nDefaultTabStop + 0.5) | 0) + 1) * nDefaultTabStop;
					if (nNewPos < nLeft)
						this.Set_Ind({FirstLine : nNewPos - nLeft}, false);
					else
						this.Set_Ind({FirstLine : 0}, false);
				}
			}
			else
			{
				var nCurTabPos = (((nFirst + nLeft) / nDefaultTabStop + 0.001) | 0) * nDefaultTabStop;

				if (LD_PageFields.XLimit - LD_PageFields.X - ParaPr.Ind.Right < nLeft + nFirst + 1.5 * nDefaultTabStop)
					return;

				if (nLeft + nFirst < nCurTabPos - 0.001)
				{
					this.Set_Ind({FirstLine : (((nFirst + nLeft) / nDefaultTabStop + 0.001) | 0) * nDefaultTabStop - nLeft}, false);
				}
				else
				{
					if (Math.abs((((nFirst + nLeft) / nDefaultTabStop + 0.001) | 0) * nDefaultTabStop - (((nLeft) / nDefaultTabStop + 0.001) | 0) * nDefaultTabStop) < 0.001 && nFirst < nDefaultTabStop)
						this.Set_Ind({FirstLine : ((((nFirst + nLeft) / nDefaultTabStop + 0.001) | 0) + 1) * nDefaultTabStop - nLeft}, false);
					else
						this.Set_Ind({Left : ((((nFirst + nLeft) / nDefaultTabStop + 0.001) | 0) + 1) * nDefaultTabStop - nFirst}, false);
				}
			}
		}
		else
		{
			if (Math.abs(nFirst) < 0.001)
			{
				if (Math.abs(nLeft) < 0.001)
					return;
				else if (nLeft > 0)
				{
					var nCurTabPos = ((nLeft / nDefaultTabStop + 0.001) | 0) * nDefaultTabStop;
					if (Math.abs(nCurTabPos - nLeft) < 0.001)
						this.Set_Ind({Left : (((nLeft / nDefaultTabStop + 0.001) | 0) - 1) * nDefaultTabStop}, false);
					else
						this.Set_Ind({Left : nCurTabPos}, false);
				}
				else
				{
					this.Set_Ind({Left : 0}, false);
				}
			}
			else if (nFirst > 0)
			{
				var nCurTabPos = (((nFirst + nLeft) / nDefaultTabStop + 0.001) | 0) * nDefaultTabStop;
				if (Math.abs(nLeft + nFirst - nCurTabPos) < 0.001)
				{
					var nPrevTabPos = Math.max(0, ((((nFirst + nLeft) / nDefaultTabStop + 0.001) | 0) - 1) * nDefaultTabStop);
					if (nPrevTabPos > nLeft)
						this.Set_Ind({FirstLine : nPrevTabPos - nLeft}, false);
					else
						this.Set_Ind({FirstLine : 0}, false);

				}
				else
				{
					this.Set_Ind({FirstLine : nCurTabPos - nLeft}, false);
				}
			}
			else
			{
				if (Math.abs(nFirst + nLeft) < 0.001)
				{
					return;
				}
				else if (nFirst + nLeft < 0)
				{
					this.Set_Ind({Left : -nFirst}, false);
				}
				else
				{
					var nCurTabPos = (((nFirst + nLeft) / nDefaultTabStop + 0.001) | 0) * nDefaultTabStop;
					if (Math.abs(nLeft + nFirst - nCurTabPos) < 0.001)
					{
						var nPrevTabPos = Math.max(0, ((((nFirst + nLeft) / nDefaultTabStop + 0.001) | 0) - 1) * nDefaultTabStop);
						this.Set_Ind({Left : nPrevTabPos - nFirst}, false);
					}
					else
					{
						this.Set_Ind({Left : nCurTabPos - nFirst}, false);
					}
				}
			}
		}

		this.CompiledPr.NeedRecalc = true;
	}
};
/**
 * Extend the paragraph to position X
 */
Paragraph.prototype.extendLastLineToPos = function(_X)
{
	var CompiledPr = this.Get_CompiledPr2(false).ParaPr;
	var Page       = this.Pages[this.Pages.length - 1];

	var X0 = Page.X;
	var X1 = Page.XLimit - X0;
	var X  = _X - X0;

	var Align = CompiledPr.Jc;
	
	if (this.isRtlDirection())
	{
		if (X < 0 || X > X1 || (X < 7.5 && AscCommon.align_Right === Align) || (X > X1 - 10 && AscCommon.align_Left === Align) || (Math.abs(X1 / 2 - X) < 10 && align_Center === Align))
			return false;
		
		if (this.IsEmpty())
		{
			if (AscCommon.align_Left !== Align)
				this.Set_Align(AscCommon.align_Left);
			
			if (Math.abs(X - X1 / 2) < 12.5)
			{
				this.Set_Align(AscCommon.align_Center);
				return true;
			}
			else if (X < 12.5)
			{
				this.Set_Align(align_Right);
				return true;
			}
			else if (X > X1 - 17.5)
			{
				this.Set_Ind({FirstLine : 12.5}, false);
				return true;
			}
		}
		
		let Tabs = CompiledPr.Tabs.Copy();
		
		if (Math.abs(X - X1 / 2) < 12.5)
			Tabs.Add(new CParaTab(tab_Center, X1 / 2));
		else if (X < 12.5)
			Tabs.Add(new CParaTab(tab_Right, X1 - 0.001));
		else
			Tabs.Add(new CParaTab(tab_Left, X1 - X));
		
		this.Set_Tabs(Tabs);
		
		this.Set_ParaContentPos(this.Get_EndPos(false), false, -1, -1);
		this.Add(new AscWord.CRunTab());
	}
	else
	{
		if (X < 0 || X > X1 || (X < 7.5 && align_Left === Align) || (X > X1 - 10 && align_Right === Align) || (Math.abs(X1 / 2 - X) < 10 && align_Center === Align))
			return false;
		
		if (true === this.IsEmpty())
		{
			if (align_Left !== Align)
			{
				this.Set_Align(align_Left);
			}
			
			if (Math.abs(X - X1 / 2) < 12.5)
			{
				this.Set_Align(align_Center);
				return true;
			}
			else if (X > X1 - 12.5)
			{
				this.Set_Align(align_Right);
				return true;
			}
			else if (X < 17.5)
			{
				this.Set_Ind({FirstLine : 12.5}, false);
				return true;
			}
		}
		
		let Tabs = CompiledPr.Tabs.Copy();
		
		if (Math.abs(X - X1 / 2) < 12.5)
			Tabs.Add(new CParaTab(tab_Center, X1 / 2));
		else if (X > X1 - 12.5)
			Tabs.Add(new CParaTab(tab_Right, X1 - 0.001));
		else
			Tabs.Add(new CParaTab(tab_Left, X));
		
		this.Set_Tabs(Tabs);
		
		this.Set_ParaContentPos(this.Get_EndPos(false), false, -1, -1);
		this.Add(new AscWord.CRunTab());
	}

	return true;
};
Paragraph.prototype.IncDec_FontSize = function(bIncrease)
{
	if (true === this.ApplyToAll)
	{
		// Apply the settings to all elements of the paragraph
		var ContentLen = this.Content.length;

		for (var CurPos = 0; CurPos < ContentLen; CurPos++)
		{
			this.Content[CurPos].Apply_TextPr(undefined, bIncrease, true);
		}
	}
	else
	{
		if (true === this.Selection.Use)
		{
			this.Apply_TextPr(undefined, bIncrease, false);
		}
		else
		{
			var CurParaPos = this.Get_ParaContentPos(false, false);
			var CurPos     = CurParaPos.Get(0);

			// First look at the element to the left and to the right (current)
			var SearchLPos = new CParagraphSearchPos();
			this.Get_LeftPos(SearchLPos, CurParaPos);

			var RItem = this.Get_RunElementByPos(CurParaPos);
			var LItem = ( false === SearchLPos.Found ? null : this.Get_RunElementByPos(SearchLPos.Pos) );

			// 1. If we are at the end of the paragraph, then we apply the given setting to the paragraph mark
			//    and add an empty run with the given settings.
			// 2. If we are in the middle of a word (a text element on both the right and the left, and both are not punctuation),
			//    then we change the settings for this word.
			// 3. In all other cases we insert an empty run with the given settings and move the cursor into this
			//    run, so that on subsequent typing the text is drawn with the needed settings.

			if (null === RItem || para_End === RItem.Type)
			{
				// The change of the paragraph mark setting is done inside
				this.Apply_TextPr(undefined, bIncrease, false);
			}
			else if (null !== RItem && null !== LItem && para_Text === RItem.Type && para_Text === LItem.Type && false === RItem.IsPunctuation() && false === LItem.IsPunctuation())
			{
				var arrParaPos = [this.GetContentPosition(false)];
				this.TrackContentPositions(arrParaPos);

				var SearchSPos = new CParagraphSearchPos();
				var SearchEPos = new CParagraphSearchPos();

				this.Get_WordStartPos(SearchSPos, CurParaPos);
				this.Get_WordEndPos(SearchEPos, CurParaPos);

				// This must not happen, since we have already checked that there is definitely text both on the right and on the left
				if (true !== SearchSPos.Found || true !== SearchEPos.Found)
					return;

				// Temporarily set the selection from the beginning to the end of the word
				this.Selection.Use = true;
				this.Set_SelectionContentPos(SearchSPos.Pos, SearchEPos.Pos);

				this.Apply_TextPr(undefined, bIncrease, false);

				// Remove the selection
				this.RemoveSelection();

				this.RefreshContentPositions(arrParaPos);
				this.SetContentPosition(arrParaPos[0], 0, 0);
			}
			else
			{
				this.Apply_TextPr(undefined, bIncrease, false);
			}
		}
	}

	return true;
};
Paragraph.prototype.Shift_NumberingLvl = function(bShift)
{
	var NumPr = this.GetNumPr();
	if (!NumPr)
		return;

	if (true != this.Selection.Use)
	{
		var NumId   = NumPr.NumId;
		var Lvl     = NumPr.Lvl;
		var NumInfo = this.Parent.CalculateNumberingValues(this, NumPr);

		if (0 === Lvl && NumInfo[Lvl] <= 1)
		{
			var oNumbering = this.Parent.GetNumbering();
			var oNum       = oNumbering.GetNum(NumId);

			var NumLvl    = oNum.GetLvl(Lvl);
			var NumParaPr = NumLvl.GetParaPr();

			var ParaPr = this.Get_CompiledPr2(false).ParaPr;

			if (undefined != NumParaPr.Ind && undefined != NumParaPr.Ind.Left)
			{
				var NewX = ParaPr.Ind.Left;
				if (true != bShift)
					NewX += AscCommonWord.Default_Tab_Stop;
				else
				{
					NewX -= AscCommonWord.Default_Tab_Stop;

					if (NewX < 0)
						NewX = 0;

					if (ParaPr.Ind.FirstLine < 0 && NewX + ParaPr.Ind.FirstLine < 0)
						NewX = -ParaPr.Ind.FirstLine;
				}

				oNum.ShiftLeftInd(NewX);

				this.private_AddPrChange();
				AscCommon.History.Add(new CChangesParagraphIndFirst(this, this.Pr.Ind.FirstLine, undefined));
				AscCommon.History.Add(new CChangesParagraphIndLeft(this, this.Pr.Ind.Left, undefined));

				// When adding a list to a paragraph, delete all its own shifts
				this.Pr.Ind.FirstLine = undefined;
				this.Pr.Ind.Left      = undefined;

				// The final style needs to be recalculated
				this.CompiledPr.NeedRecalc = true;

				this.private_UpdateTrackRevisionOnChangeParaPr(true);
			}
		}
		else
			this.IndDecNumberingLevel(!bShift);
	}
	else
		this.IndDecNumberingLevel(!bShift);
};
Paragraph.prototype.Can_IncreaseLevel = function(bIncrease)
{
	var CurLevel = AscFormat.isRealNumber(this.Pr.Lvl) ? this.Pr.Lvl : 0, NewPr, OldPr = this.Get_CompiledPr2(false).TextPr, DeltaFontSize, i, j, RunPr;
	if (bIncrease)
	{
		if (CurLevel >= 8)
		{
			return false;
		}
		NewPr = this.Internal_CompiledParaPrPresentation(CurLevel + 1).TextPr;
	}
	else
	{
		if (CurLevel <= 0)
		{
			return false;
		}
		NewPr = this.Internal_CompiledParaPrPresentation(CurLevel - 1).TextPr;
	}
	DeltaFontSize = NewPr.FontSize - OldPr.FontSize;
	if (this.Pr.DefaultRunPr && AscFormat.isRealNumber(this.Pr.DefaultRunPr.FontSize))
	{
		if (this.Pr.DefaultRunPr.FontSize + DeltaFontSize < 1)
		{
			return false;
		}
	}
	if (AscFormat.isRealNumber(this.TextPr.FontSize))
	{
		if (this.TextPr.FontSize + DeltaFontSize < 1)
		{
			return false;
		}
	}
	for (i = 0; i < this.Content.length; ++i)
	{
		if (this.Content[i].Type === para_Run)
		{
			RunPr = this.Content[i].Get_CompiledPr();
			if (RunPr.FontSize + DeltaFontSize < 1)
			{
				return false;
			}
		}
		else if (this.Content[i].Type === para_Hyperlink)
		{
			for (j = 0; j < this.Content[i].Content.length; ++j)
			{
				if (this.Content[i].Content[j].Type === para_Run)
				{
					RunPr = this.Content[i].Content[j].Get_CompiledPr();
					if (RunPr.FontSize + DeltaFontSize < 1)
					{
						return false;
					}
				}
			}
		}
	}
	return true;
};
Paragraph.prototype.Increase_Level = function(bIncrease)
{
	var CurLevel = AscFormat.isRealNumber(this.Pr.Lvl) ? this.Pr.Lvl : 0, NewPr, OldPr = this.Get_CompiledPr2(false).TextPr, DeltaFontSize, i, j, RunPr;
	if (bIncrease)
	{
		NewPr = this.Internal_CompiledParaPrPresentation(CurLevel + 1).TextPr;
		if (this.Pr.Ind && this.Pr.Ind.Left != undefined)
		{
			this.Set_Ind({FirstLine : this.Pr.Ind.FirstLine, Left : this.Pr.Ind.Left + 11.1125}, false);
		}
		this.Set_PresentationLevel(CurLevel + 1);
	}
	else
	{
		NewPr = this.Internal_CompiledParaPrPresentation(CurLevel - 1).TextPr;
		if (this.Pr.Ind && this.Pr.Ind.Left != undefined)
		{
			this.Set_Ind({FirstLine : this.Pr.Ind.FirstLine, Left : this.Pr.Ind.Left - 11.1125}, false);
		}
		this.Set_PresentationLevel(CurLevel - 1);
	}
	DeltaFontSize = NewPr.FontSize - OldPr.FontSize;
	if (DeltaFontSize !== 0)
	{
		if (this.Pr.DefaultRunPr && AscFormat.isRealNumber(this.Pr.DefaultRunPr.FontSize))
		{
			var NewParaPr = this.Pr.Copy();
			NewParaPr.DefaultRunPr.FontSize += DeltaFontSize;
			this.Set_Pr(NewParaPr);// Todo: make a separate method for setting DefaultRunPr
		}
		if (AscFormat.isRealNumber(this.TextPr.FontSize))
		{
			this.TextPr.SetFontSize(this.TextPr.FontSize + DeltaFontSize);
		}
		for (i = 0; i < this.Content.length; ++i)
		{
			if (this.Content[i].Type === para_Run)
			{
				if (AscFormat.isRealNumber(this.Content[i].Pr.FontSize))
				{
					this.Content[i].SetFontSize(this.Content[i].Pr.FontSize + DeltaFontSize);
				}
			}
			else if (this.Content[i].Type === para_Hyperlink)
			{
				for (j = 0; j < this.Content[i].Content.length; ++j)
				{
					if (this.Content[i].Content[j].Type === para_Run)
					{
						if (AscFormat.isRealNumber(this.Content[i].Content[j].Pr.FontSize))
						{
							this.Content[i].Content[j].SetFontSize(this.Content[i].Content[j].Pr.FontSize + DeltaFontSize);
						}
					}
				}
			}
		}
	}
};
Paragraph.prototype.IncreaseDecreaseIndent = function(bIncrease)
{
	if (undefined !== this.GetNumPr())
	{
		this.Shift_NumberingLvl(!bIncrease);
	}
	else
	{
		var ParaPr = this.Get_CompiledPr2(false).ParaPr;

		var LeftMargin = ParaPr.Ind.Left;
		if (UnknownValue === LeftMargin)
			LeftMargin = 0;
		else if (LeftMargin < 0)
		{
			this.Set_Ind({Left : 0}, false);
			return;
		}

		var LeftMargin_new = 0;
		if (true === bIncrease)
		{
			if (LeftMargin >= 0)
			{
				LeftMargin     = 12.5 * parseInt(10 * LeftMargin / 125);
				LeftMargin_new = ( (LeftMargin - (10 * LeftMargin) % 125 / 10) / 12.5 + 1) * 12.5;
			}

			if (LeftMargin_new < 0)
				LeftMargin_new = 12.5;
		}
		else
		{
			var TempValue  = (125 - (10 * LeftMargin) % 125);
			TempValue      = ( 125 === TempValue ? 0 : TempValue );
			LeftMargin_new = Math.max(( (LeftMargin + TempValue / 10) / 12.5 - 1 ) * 12.5, 0);
		}

		this.Set_Ind({Left : LeftMargin_new}, false);
	}

	var NewPresLvl = ( true === bIncrease ? Math.min(8, this.PresentationPr.Level + 1) : Math.max(0, this.PresentationPr.Level - 1) );
	this.Set_PresentationLevel(NewPresLvl);
};
/**
 * Correct the cursor position: If the cursor is at the beginning of some run, then we move it to the end of the
 * previous run
 */
Paragraph.prototype.Correct_ContentPos = function(CorrectEndLinePos)
{
	if (this.IsSelectionUse())
		return;

	var Count  = this.Content.length;
	var CurPos = this.CurPos.ContentPos;

	// If the cursor lands at the end of a line, then we move it to the beginning of the next one
	if (true === CorrectEndLinePos && true === this.Content[CurPos].Cursor_Is_End())
	{
		var _CurPos = CurPos + 1;

		// Skip empty runs
		while (_CurPos < Count && true === this.Content[_CurPos].Is_Empty({SkipAnchor : true}))
			_CurPos++;

		if (_CurPos < Count && true === this.Content[_CurPos].IsStartFromNewLine())
		{
			CurPos = _CurPos;
			this.Content[CurPos].MoveCursorToStartPos();
		}
	}

	while (CurPos > 0 && true === this.Content[CurPos].Cursor_Is_NeededCorrectPos() && para_Run === this.Content[CurPos - 1].Type && !this.Content[CurPos -1].IsSolid())
	{
		CurPos--;
		this.Content[CurPos].MoveCursorToEndPos();
	}

	this.CurPos.ContentPos = CurPos;
};
Paragraph.prototype.Correct_ContentPos2 = function()
{
	if (this.IsSelectionUse())
		return;

	var Count  = this.Content.length;
	var CurPos = Math.min(Math.max(0, this.CurPos.ContentPos), Count - 1);

	// It may happen that the current element turns out to be unsuitable for placing the cursor, then we look for the nearest
	// suitable one
	while (CurPos > 0 && false === this.Content[CurPos].IsCursorPlaceable())
	{
		CurPos--;
		this.Content[CurPos].MoveCursorToEndPos();
	}

	while (CurPos < Count && false === this.Content[CurPos].IsCursorPlaceable())
	{
		CurPos++;
		this.Content[CurPos].MoveCursorToStartPos(false);
	}

	// If the cursor is at the beginning or end of a hyperlink, then we move it out of the hyperlink
	while (CurPos > 0 && para_Run !== this.Content[CurPos].Type && para_Math !== this.Content[CurPos].Type && para_Field !== this.Content[CurPos].Type && para_InlineLevelSdt !== this.Content[CurPos].Type && true === this.Content[CurPos].Cursor_Is_Start())
	{
		if (false === this.Content[CurPos - 1].IsCursorPlaceable())
			break;

		CurPos--;
		this.Content[CurPos].MoveCursorToEndPos();
	}

	while (CurPos < Count && para_Run !== this.Content[CurPos].Type && para_Math !== this.Content[CurPos].Type && para_Field !== this.Content[CurPos].Type && para_InlineLevelSdt !== this.Content[CurPos].Type && true === this.Content[CurPos].Cursor_Is_End())
	{
		if (false === this.Content[CurPos + 1].IsCursorPlaceable())
			break;

		CurPos++;
		this.Content[CurPos].MoveCursorToStartPos(false);
	}

	this.private_CorrectCurPosRangeLine();

	this.CurPos.ContentPos = CurPos;

	this.Content[this.CurPos.ContentPos].CorrectContentPos();
};
Paragraph.prototype.getSelectionStartPos = function()
{
	return this.Get_ParaContentPos(true, true);
};
Paragraph.prototype.getSelectionEndPos = function()
{
	return this.Get_ParaContentPos(true, false);
};
Paragraph.prototype.getCurrentPos = function()
{
	return this.Get_ParaContentPos(false);
};
Paragraph.prototype.GetParaContentPos = function(selection, selectionStart, correctPosition)
{
	return this.Get_ParaContentPos(selection, selectionStart, correctPosition);
};
Paragraph.prototype.Get_ParaContentPos = function(bSelection, bStart, bUseCorrection)
{
	var ContentPos = new AscWord.CParagraphContentPos();

	var Pos = ( true !== bSelection ? this.CurPos.ContentPos : ( false !== bStart ? this.Selection.StartPos : this.Selection.EndPos ) );

	ContentPos.Add(Pos);

	if (Pos < 0 || Pos >= this.Content.length)
		return ContentPos;

	this.Content[Pos].Get_ParaContentPos(bSelection, bStart, ContentPos, true === bUseCorrection ? true : false);
	return ContentPos;
};
Paragraph.prototype.Set_ParaContentPos = function(ContentPos, CorrectEndLinePos, Line, Range, bCorrectPos)
{
	var Pos = ContentPos.Get(0);

	if (Pos >= this.Content.length)
		Pos = this.Content.length - 1;

	if (Pos < 0)
		Pos = 0;

	if (this.IsInFixedForm())
	{
		var nFormPos = -1;
		for (var nIndex = 0, nCount = this.Content.length; nIndex < nCount; ++nIndex)
		{
			if (this.Content[nIndex] instanceof CInlineLevelSdt && this.Content[nIndex].IsForm())
			{
				nFormPos = nIndex;
				break;
			}
		}

		if (-1 !== nFormPos)
		{
			if (Pos < nFormPos)
			{
				this.Content[nFormPos].Get_StartPos(ContentPos, 1);
				Pos = nFormPos;
			}
			else if (Pos > nFormPos)
			{
				this.Content[nFormPos].Get_EndPos(false, ContentPos, 1);
				Pos = nFormPos;
			}

			bCorrectPos = false;
		}
	}

	this.CurPos.ContentPos = Pos;
	this.Content[Pos].Set_ParaContentPos(ContentPos, 1);

	if (false !== bCorrectPos)
	{
		this.Correct_ContentPos(CorrectEndLinePos);
		this.Correct_ContentPos2();
	}

	this.CurPos.Line  = Line;
	this.CurPos.Range = Range;
};
Paragraph.prototype.Set_SelectionContentPos = function(StartContentPos, EndContentPos, CorrectAnchor, startLine, startRange, endLine, endRange)
{
	var Depth = 0;

	var Direction = 1;
	if (StartContentPos.Compare(EndContentPos) > 0)
		Direction = -1;

	var OldStartPos = Math.max(0, Math.min(this.Selection.StartPos, this.Content.length - 1));
	var OldEndPos   = Math.max(0, Math.min(this.Selection.EndPos, this.Content.length - 1));

	if (OldStartPos > OldEndPos)
	{
		OldStartPos = this.Selection.EndPos;
		OldEndPos   = this.Selection.StartPos;
	}

	var StartPos = StartContentPos.Get(Depth);
	var EndPos   = EndContentPos.Get(Depth);

	if (this.IsInFixedForm())
	{
		var nFormPos = -1;
		for (var nIndex = 0, nCount = this.Content.length; nIndex < nCount; ++nIndex)
		{
			if (this.Content[nIndex] instanceof CInlineLevelSdt && this.Content[nIndex].IsForm())
			{
				nFormPos = nIndex;
				break;
			}
		}

		if (-1 !== nFormPos)
		{
			if (StartPos < nFormPos)
			{
				this.Content[nFormPos].Get_StartPos(StartContentPos, 1);
				StartPos = nFormPos;
			}
			else if (StartPos > nFormPos)
			{
				this.Content[nFormPos].Get_EndPos(false, StartContentPos, 1);
				StartPos = nFormPos;
			}

			if (EndPos < nFormPos)
			{
				this.Content[nFormPos].Get_StartPos(EndContentPos, 1);
				EndPos = nFormPos;
			}
			else if (EndPos > nFormPos)
			{
				this.Content[nFormPos].Get_EndPos(false, EndContentPos, 1);
				EndPos = nFormPos;
			}

			CorrectAnchor = false;
		}
	}

	this.Selection.StartPos = StartPos;
	this.Selection.EndPos   = EndPos;

	// Remove the marks of the old selection
	if (OldStartPos < StartPos && OldStartPos < EndPos)
	{
		var TempStart = Math.max(0, OldStartPos);
		var TempEnd   = Math.min(Math.min(StartPos, EndPos), this.Content.length);

		for (var CurPos = TempStart; CurPos < TempEnd; CurPos++)
		{
			this.Content[CurPos].RemoveSelection(true);
		}
	}

	if (OldEndPos > StartPos && OldEndPos > EndPos)
	{
		var TempStart = Math.max(Math.max(StartPos, EndPos) + 1, 0);
		var TempEnd   = Math.min(OldEndPos, this.Content.length - 1);

		for (var CurPos = TempStart; CurPos <= TempEnd; CurPos++)
		{
			this.Content[CurPos].RemoveSelection(true);
		}
	}
	
	if (StartPos === EndPos)
	{
		this.Content[StartPos].Set_SelectionContentPos(StartContentPos, EndContentPos, Depth + 1, 0, 0);
	}
	else
	{
		if (StartPos > EndPos)
		{
			this.Content[StartPos].Set_SelectionContentPos(StartContentPos, null, Depth + 1, 0, 1);
			this.Content[EndPos].Set_SelectionContentPos(null, EndContentPos, Depth + 1, -1, 0);

			for (var CurPos = EndPos + 1; CurPos < StartPos; CurPos++)
				this.Content[CurPos].SelectAll(-1);
		}
		else// if ( StartPos < EndPos )
		{
			this.Content[StartPos].Set_SelectionContentPos(StartContentPos, null, Depth + 1, 0, -1);
			this.Content[EndPos].Set_SelectionContentPos(null, EndContentPos, Depth + 1, 1, 0);

			for (var CurPos = StartPos + 1; CurPos < EndPos; CurPos++)
				this.Content[CurPos].SelectAll(1);
		}

		// TODO: Implement selecting the hyperlink as a whole (the selection itself is done here, but it is unclear how to
		//       handle Shift + left/right further)

		// Do as in Word: the hyperlink is selected as a whole if the selection goes beyond the hyperlink
		//            if ( para_Hyperlink === this.Content[StartPos].Type && true !==
		// this.Content[StartPos].IsSelectionEmpty(true) ) this.Content[StartPos].SelectAll( StartPos > EndPos ? -1 :
		// 1 );  if ( para_Hyperlink === this.Content[EndPos].Type && true !==
		// this.Content[EndPos].IsSelectionEmpty(true) ) this.Content[EndPos].SelectAll( StartPos > EndPos ? -1 : 1
		// );
	}

	if (false !== CorrectAnchor)
	{
		// An additional check. If the whole paragraph is visually selected (i.e. all the text and the paragraph mark
		// necessarily!), then we select the whole paragraph entirely, so that all attached objects also fall into the selection.
		// But if the paragraph is not selected entirely, then we deselect the attached objects located at
		// the beginning of the paragraph.

		if (true === this.Selection_CheckParaEnd())
		{
			// This branch is needed for selecting the floating objects located at the beginning of the paragraph, when the whole paragraph is selected

			var bNeedSelectAll = true;
			var StartPos       = Math.min(this.Selection.StartPos, this.Selection.EndPos);
			for (var Pos = 0; Pos <= StartPos; Pos++)
			{
				if (false === this.Content[Pos].IsSelectedAll({SkipAnchor : true}))
				{
					bNeedSelectAll = false;
					break;
				}
			}

			if (true === bNeedSelectAll)
			{
				if (1 === Direction)
					this.Selection.StartPos = 0;
				else
					this.Selection.EndPos = 0;

				for (var Pos = 0; Pos <= StartPos; Pos++)
				{
					this.Content[Pos].SelectAll(Direction);
				}
			}
		}
		else if (true !== this.IsSelectionEmpty(true)
			&& ((1 === Direction && true === this.Selection.StartManually) || (1 !== Direction && true === this.Selection.EndManually)))
		{
			// This branch is needed for deselecting the floating objects located at the beginning of the paragraph, when the paragraph
			// is not selected entirely. Note that this branch makes sense only when direction = 1, so whether the whole
			// paragraph is selected or not is checked by whether para_End falls into the selection. In addition, we do nothing with the selection
			// if it is empty.

			var bNeedCorrectLeftPos = true;
			var _StartPos           = Math.min(StartPos, EndPos);
			var _EndPos             = Math.max(StartPos, EndPos);
			for (var Pos = 0; Pos < _StartPos; Pos++)
			{
				if (true !== this.Content[Pos].IsEmpty({SkipAnchor : true}))
				{
					bNeedCorrectLeftPos = false;
					break;
				}
			}

			if (true === bNeedCorrectLeftPos)
			{
				for (var nPos = _StartPos; nPos <= _EndPos; ++nPos)
				{
					if (true === this.Content[nPos].SkipAnchorsAtSelectionStart(Direction))
					{
						if (1 === Direction)
						{
							if (nPos + 1 > this.Selection.EndPos)
								break;

							this.Selection.StartPos = nPos + 1;
						}
						else
						{
							if (nPos + 1 > this.Selection.StartPos)
								break;

							this.Selection.EndPos = nPos + 1;
						}

						this.Content[nPos].RemoveSelection();
					}
					else
					{
						break;
					}
				}
			}
		}
	}
	
	this.SetSelectionLineRangePos(true, startLine, startRange);
	this.SetSelectionLineRangePos(false, endLine, endRange);
};
Paragraph.prototype.SetSelectionLineRangePos = function(isStart, line, range)
{
	if (isStart)
	{
		this.Selection.StartLine  = undefined === line ? -1 : line;
		this.Selection.StartRange = undefined === range ? -1 : range;
	}
	else
	{
		this.Selection.EndLine  = undefined === line ? -1 : line;
		this.Selection.EndRange = undefined === range ? -1 : range;
	}
};
/**
 * Set the selection positions inside this paragraph
 * NB: This function does not start a selection in the paragraph, it only sets its bounds!!!
 * @param oStartPos {AscWord.CParagraphContentPos}
 * @param oEndPos {AscWord.CParagraphContentPos}
 * @param [isCorrectAnchor=true] {boolean}
 */
Paragraph.prototype.SetSelectionContentPos = function(oStartPos, oEndPos, isCorrectAnchor)
{
	return this.Set_SelectionContentPos(oStartPos, oEndPos, isCorrectAnchor);
};
/**
 * Set the start position of the selection inside this paragraph
 * NB: This function does not start a selection in the paragraph, it only sets its start bound
 * @param startPos {AscWord.CParagraphContentPos}
 */
Paragraph.prototype.SetSelectionStartContentPos = function(startPos)
{
	return this.SetSelectionContentPos(startPos, this.Get_ParaContentPos(true, false, false), false);
};
/**
 * Set the end position of the selection inside this paragraph
 * NB: This function does not start a selection in the paragraph, it only sets its end bound
 * @param endPos {AscWord.CParagraphContentPos}
 */
Paragraph.prototype.SetSelectionEndContentPos = function(endPos)
{
	return this.Set_SelectionContentPos(this.Get_ParaContentPos(true, true, false), endPos, true);
};
Paragraph.prototype.private_GetClosestPosInCombiningMark = function(oContentPos, nDiff)
{
	if (undefined === nDiff)
		nDiff = 0;

	let oSearchPos;
	let oCurrentPos  = oContentPos;

	let nBefore = 0, nAfter = 0;
	while (true)
	{
		let oNext = this.GetNextRunElement(oCurrentPos);
		let oPrev = this.GetPrevRunElement(oCurrentPos);

		if (!oPrev
			|| !oNext
			|| !oPrev.IsText()
			|| !oNext.IsText()
			|| !oNext.IsCombiningMark())
			break;

		nBefore += oNext.GetWidthVisible();

		if (!oSearchPos)
			oSearchPos = new CParagraphSearchPos();
		else
			oSearchPos.Reset();

		this.Get_LeftPos(oSearchPos, oCurrentPos);

		if (!oSearchPos.IsFound())
			break;

		oCurrentPos = oSearchPos.GetPos().Copy();
	}

	let oBeforePos = oCurrentPos.Copy();

	oCurrentPos  = oContentPos;
	while (true)
	{
		let oNext = this.GetNextRunElement(oCurrentPos);
		let oPrev = this.GetPrevRunElement(oCurrentPos);

		if (!oPrev
			|| !oNext
			|| !oPrev.IsText()
			|| !oNext.IsText()
			|| !oNext.IsCombiningMark())
			break;

		nAfter += oNext.GetWidthVisible();

		if (!oSearchPos)
			oSearchPos = new CParagraphSearchPos();
		else
			oSearchPos.Reset();

		this.Get_RightPos(oSearchPos, oCurrentPos, false);

		if (!oSearchPos.IsFound())
			break;

		oCurrentPos = oSearchPos.GetPos().Copy();
	}

	return (nBefore + nDiff < nAfter - nDiff ? oBeforePos : oCurrentPos);
};
Paragraph.prototype.private_CorrectPosInCombiningMark = function(oContentPos, isForward)
{
	let oSearchPos;
	let oCurrentPos  = oContentPos;
	
	function canCombinePositions(nextPos)
	{
		let depth = oContentPos.GetDepth();
		if (depth !== nextPos.GetDepth())
			return false;
		
		for (let i = 0; i < depth - 2; ++i)
		{
			if (oContentPos.Get(i) !== nextPos.Get(i))
				return false;
			
		}
		return true;
	}

	while (true)
	{
		let oNext = this.GetNextRunElement(oCurrentPos);
		let oPrev = this.GetPrevRunElement(oCurrentPos);

		if (!oPrev
			|| !oNext
			|| (!oPrev.IsText() && !oPrev.IsMathText())
			|| (!oNext.IsText() && !oNext.IsMathText())
			|| !oNext.IsCombiningMark())
			break;

		if (!oSearchPos)
			oSearchPos = new CParagraphSearchPos();
		else
			oSearchPos.Reset();

		if (isForward)
			this.Get_RightPos(oSearchPos, oCurrentPos, false);
		else
			this.Get_LeftPos(oSearchPos, oCurrentPos);

		if (!oSearchPos.IsFound())
			break;
		
		let newPos = oSearchPos.GetPos();
		if (!canCombinePositions(newPos))
			break;
		
		oCurrentPos = newPos.Copy();
	}

	return oCurrentPos;
};
/**
 * @returns {ParagraphSearchPositionXY}
 */
Paragraph.prototype.getSearchPosByXY = function(x, y, page, yIsLine, stepEnd, centerMode)
{
	let logicDocument = this.GetLogicDocument();
	if (stepEnd && logicDocument && logicDocument.IsSelectParagraphEndMark)
		stepEnd = logicDocument.IsSelectParagraphEndMark();
	
	let searchPos = new AscWord.ParagraphSearchPositionXY();
	searchPos.init(this, stepEnd, centerMode);
	
	if (yIsLine)
		searchPos.searchByLine(x, y, page);
	else
		searchPos.searchByXY(x, y, page);
	
	return searchPos;
};
Paragraph.prototype.GetCursorPosXY = function()
{
	return {X : this.CurPos.RealX, Y : this.CurPos.RealY};
};
Paragraph.prototype.MoveCursorLeft = function(AddToSelect, Word)
{
	let isSelectAll = this.IsSelectedAll();
	
	if (true === this.Selection.Use)
	{
		var EndSelectionPos   = this.Get_ParaContentPos(true, false);
		var StartSelectionPos = this.Get_ParaContentPos(true, true);

		if (true !== AddToSelect)
		{
			var oPlaceHolderObject = this.GetPlaceHolderObject();
			var oPresentationField = this.GetPresentationField();

			// Sometimes the position needs to be corrected, for example in formulas
			var CorrectedStartPos = this.Get_ParaContentPos(true, true, true);
			var CorrectedEndPos   = this.Get_ParaContentPos(true, false, true);

			var SelectPos = CorrectedStartPos;
			if (CorrectedStartPos.Compare(CorrectedEndPos) > 0)
				SelectPos = CorrectedEndPos;

			this.RemoveSelection();

			var oResultPos = SelectPos;

			if ((oPlaceHolderObject && ((oPlaceHolderObject instanceof CInlineLevelSdt) || (oPlaceHolderObject instanceof ParaMath))) || oPresentationField)
			{
				var oSearchPos = new CParagraphSearchPos();
				this.GetCursorLeftPos(oSearchPos, SelectPos);
				oResultPos = oSearchPos.Pos;
			}

			this.Set_ParaContentPos(oResultPos, true, -1, -1);
		}
		else
		{
			var SearchPos          = new CParagraphSearchPos();
			SearchPos.ForSelection = true;

			if (true === Word)
				this.Get_WordStartPos(SearchPos, EndSelectionPos);
			else
				this.GetCursorLeftPos(SearchPos, EndSelectionPos);

			if (true === SearchPos.Found)
			{
				this.Set_SelectionContentPos(StartSelectionPos, SearchPos.Pos);
			}
			else
			{
				return false;
			}
		}
	}
	else
	{
		var SearchPos  = new CParagraphSearchPos();
		var ContentPos = this.Get_ParaContentPos(false, false);

		if (true === AddToSelect)
			SearchPos.ForSelection = true;

		if (true === Word)
			this.Get_WordStartPos(SearchPos, ContentPos);
		else
			this.GetCursorLeftPos(SearchPos, ContentPos);

		if (true === AddToSelect)
		{
			if (true === SearchPos.Found)
			{
				// There is no selection yet, add it from the current position
				this.Selection.Use = true;
				this.Set_SelectionContentPos(ContentPos, SearchPos.Pos);
			}
			else
			{
				this.Selection.Use = false;
				return false;
			}
		}
		else
		{
			if (true === SearchPos.Found)
			{
				this.Set_ParaContentPos(SearchPos.Pos, true, -1, -1);
			}
			else
			{
				return false;
			}
		}
	}

	// Update the current X,Y position. If there is a selection, then update by the end of the selection
	if (true === this.Selection.Use)
	{
		this.updateSelectionLineInfo();
		
		var SelectionEndPos = this.Get_ParaContentPos(true, false);
		this.Set_ParaContentPos(SelectionEndPos, false, this.Selection.EndLine, this.Selection.EndRange);
		
		// To have the ability to deselect a paragraph mark
		if (!isSelectAll)
			this.CheckSmartSelection();
	}

	this.Internal_Recalculate_CurPos(true, false, false);

	this.CurPos.RealX = this.CurPos.X;
	this.CurPos.RealY = this.CurPos.Y;

	return true;
};
Paragraph.prototype.MoveCursorLeftWithSelectionFromEnd = function(Word)
{
	this.MoveCursorToEndPos(true, true);
	this.MoveCursorLeft(true, Word);
};
Paragraph.prototype.MoveCursorRight = function(AddToSelect, Word)
{
	if (true === this.Selection.Use)
	{
		var EndSelectionPos   = this.Get_ParaContentPos(true, false);
		var StartSelectionPos = this.Get_ParaContentPos(true, true);

		if (true !== AddToSelect)
		{
			// Check whether the end of the paragraph fell into the selection
			if (true === this.Selection_CheckParaEnd())
			{
				this.RemoveSelection();
				this.MoveCursorToEndPos(false);
				return false;
			}
			else
			{
				var oPlaceHolderObject = this.GetPlaceHolderObject();
				var oPresentationField = this.GetPresentationField();

				// Sometimes the position needs to be corrected, for example in formulas
				var CorrectedStartPos = this.Get_ParaContentPos(true, true, true);
				var CorrectedEndPos   = this.Get_ParaContentPos(true, false, true);

				var SelectPos = CorrectedEndPos;
				if (CorrectedStartPos.Compare(CorrectedEndPos) > 0)
					SelectPos = CorrectedStartPos;

				this.RemoveSelection();

				var oResultPos = SelectPos;
				
				if ((oPlaceHolderObject && ((oPlaceHolderObject instanceof CInlineLevelSdt) || (oPlaceHolderObject instanceof ParaMath))) || oPresentationField)
				{
					var oSearchPos = new CParagraphSearchPos();
					this.GetCursorRightPos(oSearchPos, SelectPos);
					oResultPos = oSearchPos.Pos;
				}

				this.Set_ParaContentPos(oResultPos, true, -1, -1);
			}
		}
		else
		{
			var SearchPos          = new CParagraphSearchPos();
			SearchPos.ForSelection = true;

			if (true === Word)
				this.Get_WordEndPos(SearchPos, EndSelectionPos, true);
			else
				this.GetCursorRightPos(SearchPos, EndSelectionPos, true);

			if (true === SearchPos.Found)
			{
				this.Set_SelectionContentPos(StartSelectionPos, SearchPos.Pos);
			}
			else
			{
				return false;
			}
		}
	}
	else
	{
		var SearchPos  = new CParagraphSearchPos();
		var ContentPos = this.Get_ParaContentPos(false, false);

		if (true === AddToSelect)
			SearchPos.ForSelection = true;

		if (true === Word)
			this.Get_WordEndPos(SearchPos, ContentPos, AddToSelect);
		else
			this.GetCursorRightPos(SearchPos, ContentPos, AddToSelect);

		if (true === AddToSelect)
		{
			if (true === SearchPos.Found)
			{
				// There is no selection yet, add it from the current position
				this.Selection.Use = true;
				this.Set_SelectionContentPos(ContentPos, SearchPos.Pos);
			}
			else
			{
				this.Selection.Use = false;
				return false;
			}
		}
		else
		{
			if (true === SearchPos.Found)
			{
				this.Set_ParaContentPos(SearchPos.Pos, true, -1, -1);
			}
			else
			{
				return false;
			}
		}
	}

	if (this.IsSelectionUse())
	{
		this.updateSelectionLineInfo();
		
		var SelectionEndPos = this.Get_ParaContentPos(true, false);
		this.Set_ParaContentPos(SelectionEndPos, false, this.Selection.EndLine, this.Selection.EndRange);
		this.CheckSmartSelection();
	}

	this.Internal_Recalculate_CurPos(true, false, false);

	this.CurPos.RealX = this.CurPos.X;
	this.CurPos.RealY = this.CurPos.Y;

	return true;
};
Paragraph.prototype.MoveCursorRightWithSelectionFromStart = function(Word)
{
	this.MoveCursorToStartPos(false);
	this.MoveCursorRight(true, Word);
};
Paragraph.prototype.MoveCursorToXY = function(X, Y, bLine, bDontChangeRealPos, CurPage)
{
	if (!this.IsRecalculated())
		return;

	var SearchPosXY = this.getSearchPosByXY(X, Y, CurPage, bLine, false);

	this.Set_ParaContentPos(SearchPosXY.getPos(), false, SearchPosXY.getLine(), SearchPosXY.getRange());
	this.Internal_Recalculate_CurPos(false, false, false);

	if (bDontChangeRealPos != true)
	{
		this.CurPos.RealX = this.CurPos.X;
		this.CurPos.RealY = this.CurPos.Y;
	}

	if (true != bLine)
	{
		this.CurPos.RealX = X;
		this.CurPos.RealY = Y;
	}
};
/**
 * Find the position of the given element. (It is better to use this function when the paragraph is calculated)
 * @returns {null | AscWord.CParagraphContentPos}
 */
Paragraph.prototype.Get_PosByElement = function(Class)
{
	if (!Class)
		return null;

	var ContentPos = new AscWord.CParagraphContentPos();

	// First try to determine the location from the calculation data
	var CurRange = Class.StartRange;
	var CurLine  = Class.StartLine;

	if (undefined !== this.Lines[CurLine] && undefined !== this.Lines[CurLine].Ranges[CurRange])
	{
		var StartPos = this.Lines[CurLine].Ranges[CurRange].StartPos;
		var EndPos   = this.Lines[CurLine].Ranges[CurRange].EndPos;

		if (0 <= StartPos && StartPos < this.Content.length && 0 <= EndPos && EndPos < this.Content.length)
		{
			for (var CurPos = StartPos; CurPos <= EndPos; CurPos++)
			{
				var Element = this.Content[CurPos];
				ContentPos.Update(CurPos, 0);

				if (true === Element.Get_PosByElement(Class, ContentPos, 1, true, CurRange, CurLine))
					return ContentPos;
			}
		}
	}

	// If we got here, it means we never found the given class. Let us try to find it using
	// a search through the whole paragraph, and not in the given segment

	var ContentLen = this.Content.length;
	for (var CurPos = 0; CurPos < ContentLen; CurPos++)
	{
		var Element = this.Content[CurPos];

		ContentPos.Update(CurPos, 0);

		if (true === Element.Get_PosByElement(Class, ContentPos, 1, false, -1, -1))
			return ContentPos;
	}

	return null;
};
Paragraph.prototype.GetPosByElement = function(oClass)
{
	return this.Get_PosByElement(oClass);
};
/**
 * Get the list of classes by the given position
 */
Paragraph.prototype.Get_ClassesByPos = function(ContentPos)
{
	var Classes = [];

	var CurPos = ContentPos.Get(0);
	if (0 <= CurPos && CurPos <= this.Content.length - 1)
		this.Content[CurPos].Get_ClassesByPos(Classes, ContentPos, 1);

	return Classes;
};
Paragraph.prototype.GetClassesByPos = function(oContentPos)
{
	return this.Get_ClassesByPos(oContentPos);
};
Paragraph.prototype.GetClassByPos = function(oContentPos)
{
	var arrClasses = this.GetClassesByPos(oContentPos);
	if (arrClasses.length > 0)
		return arrClasses[arrClasses.length - 1];

	return null;
};
/**
 * Get the text element by the given position
 */
Paragraph.prototype.Get_RunElementByPos = function(ContentPos)
{
	var CurPos     = ContentPos.Get(0);
	var ContentLen = this.Content.length;

	// First look in the current element
	var Element = this.Content[CurPos].Get_RunElementByPos(ContentPos, 1);

	// If the given position was the last one in the current element, then we look in the next
	while (null === Element)
	{
		CurPos++;

		if (CurPos >= ContentLen)
			break;

		Element = this.Content[CurPos].Get_RunElementByPos();
	}

	return Element;
};
Paragraph.prototype.Get_PageStartPos = function(CurPage)
{
	var CurLine  = this.Pages[CurPage].StartLine;
	var CurRange = 0;

	return this.Get_StartRangePos2(CurLine, CurRange);
};
Paragraph.prototype.Get_LeftPos = function(SearchPos, ContentPos)
{
	SearchPos.InitComplexFields(this.GetComplexFieldsByPos(ContentPos, true));

	var Depth  = 0;
	var CurPos = ContentPos.Get(Depth);

	SearchPos.Pos.Update(CurPos, Depth);
	this.Content[CurPos].Get_LeftPos(SearchPos, ContentPos, Depth + 1, true);

	if (true === SearchPos.Found)
		return true;

	CurPos--;

	if (CurPos >= 0 && this.Content[CurPos + 1].IsStopCursorOnEntryExit())
	{
		// When leaving a formula we stand at the end of the run
		SearchPos.Pos.Update(CurPos, Depth);
		this.Content[CurPos].Get_EndPos(false, SearchPos.Pos, Depth + 1);
		SearchPos.Found = true;
		return true;
	}

	while (CurPos >= 0)
	{
		SearchPos.Pos.Update(CurPos, Depth);
		this.Content[CurPos].Get_LeftPos(SearchPos, ContentPos, Depth + 1, false);

		if (true === SearchPos.Found)
			return true;

		CurPos--;
	}

	return false;
};
/**
 * Unlike the ordinary function, here we check the correctness of the cursor position
 */
Paragraph.prototype.GetCursorLeftPos = function(oSearchPos, oContentPos)
{
	this.Get_LeftPos(oSearchPos, oContentPos);
	
	if (oSearchPos.Found)
		oSearchPos.Pos = this.private_CorrectPosInCombiningMark(oSearchPos.GetPos(), false);
};
Paragraph.prototype.Get_RightPos = function(SearchPos, ContentPos, StepEnd)
{
	SearchPos.InitComplexFields(this.GetComplexFieldsByPos(ContentPos, true));

	var Depth  = 0;
	var CurPos = ContentPos.Get(Depth);

	SearchPos.Found = true;
	while (SearchPos.Found)
	{
		SearchPos.Found = false;

		SearchPos.Pos.Update(CurPos, Depth);
		this.Content[CurPos].Get_RightPos(SearchPos, ContentPos, Depth + 1, true, StepEnd);

		if (SearchPos.Found)
			return true;
	}

	CurPos++;

	var Count = this.Content.length;
	if (CurPos < Count && this.Content[CurPos - 1].IsStopCursorOnEntryExit())
	{
		// When leaving a formula we stand at the end of the run
		SearchPos.Pos.Update(CurPos, Depth);
		this.Content[CurPos].Get_StartPos(SearchPos.Pos, Depth + 1);
		SearchPos.Found = true;
		return true;
	}

	while (CurPos < Count)
	{
		SearchPos.Pos.Update(CurPos, Depth);
		this.Content[CurPos].Get_RightPos(SearchPos, ContentPos, Depth + 1, false, StepEnd);

		if (true === SearchPos.Found)
			return true;

		CurPos++;
	}

	return false;
};
/**
 * Unlike the ordinary function, here we check the correctness of the cursor position
 */
Paragraph.prototype.GetCursorRightPos = function(oSearchPos, oContentPos, isStepEnd)
{
	this.Get_RightPos(oSearchPos, oContentPos, isStepEnd);
	
	if (oSearchPos.Found)
		oSearchPos.Pos = this.private_CorrectPosInCombiningMark(oSearchPos.GetPos(), true);
};
Paragraph.prototype.Get_WordStartPos = function(SearchPos, ContentPos)
{
	SearchPos.InitComplexFields(this.GetComplexFieldsByPos(ContentPos, true));

	var Depth  = 0;
	var CurPos = ContentPos.Get(Depth);

	this.Content[CurPos].Get_WordStartPos(SearchPos, ContentPos, Depth + 1, true);

	if (true === SearchPos.UpdatePos)
		SearchPos.Pos.Update2(CurPos, Depth);

	if (true === SearchPos.Found)
		return;

	CurPos--;

	if (SearchPos.Shift && CurPos >= 0 && this.Content[CurPos].IsStopCursorOnEntryExit())
	{
		SearchPos.Found = true;
		return;
	}

	if (CurPos >= 0 && this.Content[CurPos + 1].IsStopCursorOnEntryExit())
	{
		this.Content[CurPos].Get_EndPos(false, SearchPos.Pos, Depth + 1);
		SearchPos.Pos.Update2(CurPos, Depth);
		SearchPos.Found = true;
		return;
	}

	while (CurPos >= 0)
	{
		this.Content[CurPos].Get_WordStartPos(SearchPos, ContentPos, Depth + 1, false);

		if (true === SearchPos.UpdatePos)
			SearchPos.Pos.Update2(CurPos, Depth);

		if (true === SearchPos.Found)
			return;

		CurPos--;

		if (SearchPos.Shift && CurPos >= 0 && this.Content[CurPos].IsStopCursorOnEntryExit())
		{
			SearchPos.Found = true;
			return;
		}

		if (CurPos >= 0 && this.Content[CurPos + 1].IsStopCursorOnEntryExit())
		{
			this.Content[CurPos].Get_EndPos(false, SearchPos.Pos, Depth + 1);
			SearchPos.Pos.Update2(CurPos, Depth);
			SearchPos.Found = true;
			return;
		}
	}

	if (SearchPos.Shift)
		SearchPos.Found = true;
};
Paragraph.prototype.Get_WordEndPos = function(SearchPos, ContentPos, StepEnd)
{
	SearchPos.InitComplexFields(this.GetComplexFieldsByPos(ContentPos, true));

	var Depth  = 0;
	var CurPos = ContentPos.Get(Depth);

	this.Content[CurPos].Get_WordEndPos(SearchPos, ContentPos, Depth + 1, true, StepEnd);

	if (true === SearchPos.UpdatePos)
		SearchPos.Pos.Update2(CurPos, Depth);

	if (true === SearchPos.Found)
		return;

	CurPos++;

	var Count = this.Content.length;

	if (SearchPos.Shift && CurPos < Count && this.Content[CurPos].IsStopCursorOnEntryExit())
	{
		SearchPos.Found = true;
		return;
	}

	if (CurPos < Count && this.Content[CurPos - 1].IsStopCursorOnEntryExit())
	{
		this.Content[CurPos].Get_StartPos(SearchPos.Pos, Depth + 1);
		SearchPos.Pos.Update2(CurPos, Depth);
		SearchPos.Found = true;
		return;
	}

	while (CurPos < Count)
	{
		this.Content[CurPos].Get_WordEndPos(SearchPos, ContentPos, Depth + 1, false, StepEnd);

		if (true === SearchPos.UpdatePos)
			SearchPos.Pos.Update2(CurPos, Depth);

		if (true === SearchPos.Found)
			return;

		CurPos++;

		if (SearchPos.Shift && CurPos < Count && this.Content[CurPos].IsStopCursorOnEntryExit())
		{
			SearchPos.Found = true;
			return;
		}

		if (CurPos < Count && this.Content[CurPos - 1].IsStopCursorOnEntryExit())
		{
			this.Content[CurPos].Get_StartPos(SearchPos.Pos, Depth + 1);
			SearchPos.Pos.Update2(CurPos, Depth);
			SearchPos.Found = true;
			return;
		}
	}

	if (SearchPos.Shift)
		SearchPos.Found = true;
};
Paragraph.prototype.Get_EndRangePos = function(ContentPos)
{
	let SearchPos = new CParagraphSearchPos();
	
	var LinePos = this.Get_ParaPosByContentPos(ContentPos);

	var CurLine  = LinePos.Line;
	var CurRange = LinePos.Range;

	if (this.Lines.length <= 0 || !this.Lines[CurLine] || !this.Lines[CurLine].Ranges[CurRange])
	{
		SearchPos.Pos   = this.Get_EndPos();
		SearchPos.Line  = 0;
		SearchPos.Range = 0;
		return;
	}

	var Range    = this.Lines[CurLine].Ranges[CurRange];
	var StartPos = Range.StartPos;
	var EndPos   = Range.EndPos;

	SearchPos.Line  = CurLine;
	SearchPos.Range = CurRange;

	// Look in the given segment
	for (var CurPos = StartPos; CurPos <= EndPos; CurPos++)
	{
		var Item = this.Content[CurPos];

		if (true === Item.Get_EndRangePos(CurLine, CurRange, SearchPos, 1))
			SearchPos.Pos.Update(CurPos, 0);
	}

	SearchPos.Pos = this.private_CorrectPosInCombiningMark(SearchPos.Pos, true);
	return SearchPos;
};
Paragraph.prototype.Get_StartRangePos = function(ContentPos)
{
	let SearchPos = new CParagraphSearchPos();
	
	var LinePos = this.Get_ParaPosByContentPos(ContentPos);

	var CurLine  = LinePos.Line;
	var CurRange = LinePos.Range;

	if (this.Lines.length <= 0 || !this.Lines[CurLine] || !this.Lines[CurLine].Ranges[CurRange])
	{
		SearchPos.Pos   = this.Get_StartPos();
		SearchPos.Line  = 0;
		SearchPos.Range = 0;
		return;
	}

	var Range    = this.Lines[CurLine].Ranges[CurRange];
	var StartPos = Range.StartPos;
	var EndPos   = Range.EndPos;

	SearchPos.Line  = CurLine;
	SearchPos.Range = CurRange;

	// Look in the given segment
	for (var CurPos = EndPos; CurPos >= StartPos; CurPos--)
	{
		var Item = this.Content[CurPos];

		if (true === Item.Get_StartRangePos(CurLine, CurRange, SearchPos, 1))
			SearchPos.Pos.Update(CurPos, 0);
	}

	SearchPos.Pos = this.private_CorrectPosInCombiningMark(SearchPos.Pos, false);
	return SearchPos;
};
Paragraph.prototype.Get_StartRangePos2 = function(CurLine, CurRange)
{
	if (!this.Lines[CurLine] || !this.Lines[CurLine].Ranges[CurRange])
		return new AscWord.CParagraphContentPos();

	var ContentPos = new AscWord.CParagraphContentPos();
	var Depth      = 0;

	var Pos = this.Lines[CurLine].Ranges[CurRange].StartPos;
	ContentPos.Update(Pos, Depth);

	this.Content[Pos].Get_StartRangePos2(CurLine, CurRange, ContentPos, Depth + 1);
	return ContentPos;
};
Paragraph.prototype.Get_EndRangePos2 = function(CurLine, CurRange, stepEnd)
{
	var ContentPos = new AscWord.CParagraphContentPos();
	if (!this.Lines[CurLine] || !this.Lines[CurLine].Ranges[CurRange])
		return ContentPos;

	var Depth = 0;
	var Pos   = this.Lines[CurLine].Ranges[CurRange].EndPos;
	if (false === stepEnd && Pos === this.Content.length - 1 && Pos > 0)
		--Pos;
	
	ContentPos.Update(Pos, Depth);
	this.Content[Pos].Get_EndRangePos2(CurLine, CurRange, ContentPos, Depth + 1);
	
	return ContentPos;
};
Paragraph.prototype.Get_StartPos = function()
{
	var ContentPos = new AscWord.CParagraphContentPos();
	var Depth      = 0;

	ContentPos.Update(0, Depth);

	this.Content[0].Get_StartPos(ContentPos, Depth + 1);
	return ContentPos;
};
/**
 * Correct the specified position to a placeable position within the paragraph
 * @param {AscWord.CParagraphContentPos} paraPos
 * @returns {AscWord.CParagraphContentPos}
 */
Paragraph.prototype.GetCursorPlaceablePos = function(paraPos)
{
	let obj = this.GetClassesByPos(paraPos);
	if (obj.length && obj[obj.length - 1] instanceof AscWord.Run)
		return paraPos;
	
	for (let i = 0; i < obj.length; ++i)
	{
		if (!obj[i].IsCursorPlaceable())
		{
			let parent = i ? obj[i - 1] : this;
			let curPos = paraPos.Get(i);
			
			let contentLen = parent.Content.length;
			let checkEndPos = true;
			while (curPos > 0 && !parent.Content[curPos].IsCursorPlaceable())
				--curPos;
			
			while (curPos < contentLen && !parent.Content[curPos].IsCursorPlaceable())
			{
				checkEndPos = false;
				++curPos;
			}
			
			if (parent.Content[curPos].IsCursorPlaceable())
			{
				let contentPos = parent === this ? new AscWord.CParagraphContentPos() : this.Get_PosByElement(parent);
				contentPos.Update(curPos, contentPos.GetDepth() + 1);
				// TODO: Need to check IsCursorPlaceable for inner objects (GetStartPlaceablePos/GetEndPlaceablePos)
				if (checkEndPos)
					parent.Content[curPos].Get_EndPos(true, contentPos, contentPos.GetDepth() + 1);
				else
					parent.Content[curPos].Get_StartPos(contentPos, contentPos.GetDepth() + 1);
				return contentPos;
			}
		}
	}
	
	return paraPos;
};
/**
 * Get the start position in the paragraph
 * @returns {AscWord.CParagraphContentPos}
 */
Paragraph.prototype.GetStartPos = function()
{
	return this.Get_StartPos();
};
Paragraph.prototype.Get_EndPos = function(BehindEnd)
{
	var ContentPos = new AscWord.CParagraphContentPos();
	var Depth      = 0;

	var ContentLen = this.Content.length;
	ContentPos.Update(ContentLen - 1, Depth);

	this.Content[ContentLen - 1].Get_EndPos(BehindEnd, ContentPos, Depth + 1);
	return ContentPos;
};
Paragraph.prototype.Get_EndPos2 = function(BehindEnd)
{
	var ContentPos = new AscWord.CParagraphContentPos();
	var Depth      = 0;

	var ContentLen = this.Content.length;
	var Pos;
	if (this.Content.length > 1)
	{
		Pos = ContentLen - 2;
	}
	else
	{
		Pos = ContentLen - 1;
	}

	ContentPos.Update(Pos, Depth);

	this.Content[Pos].Get_EndPos(BehindEnd, ContentPos, Depth + 1);
	return ContentPos;
};
Paragraph.prototype.GetEndPos = function(isBehindEnd)
{
	return this.Get_EndPos(isBehindEnd);
};
/**
 * Compose a list of run elements that come after the given position
 * @param oRunElements {CParagraphRunElements}
 */
Paragraph.prototype.GetNextRunElements = function(oRunElements)
{
	var ContentPos = oRunElements.ContentPos;
	var CurPos     = ContentPos.Get(0);
	var ContentLen = this.Content.length;

	oRunElements.UpdatePos(CurPos, 0);
	this.Content[CurPos].GetNextRunElements(oRunElements, true, 1);

	CurPos++;
	while (CurPos < ContentLen)
	{
		if (oRunElements.IsEnoughElements())
			break;

		oRunElements.UpdatePos(CurPos, 0);
		this.Content[CurPos].GetNextRunElements(oRunElements, false, 1);

		if (oRunElements.Count <= 0)
			break;

		CurPos++;
	}
};
/**
 * Compose a list of run elements that come before the given position
 * @param oRunElements {CParagraphRunElements}
 */
Paragraph.prototype.GetPrevRunElements = function(oRunElements)
{
	var ContentPos = oRunElements.ContentPos;
	var CurPos     = ContentPos.Get(0);

	oRunElements.UpdatePos(CurPos, 0);
	this.Content[CurPos].GetPrevRunElements(oRunElements, true, 1);

	CurPos--;

	while (CurPos >= 0)
	{
		if (oRunElements.IsEnoughElements())
			break;

		oRunElements.UpdatePos(CurPos, 0);
		this.Content[CurPos].GetPrevRunElements(oRunElements, false, 1);

		CurPos--;
	}
};
/**
 * Get the run element following the cursor
 * @param {AscWord.CParagraphContentPos} [oParaPos=undefined]
 * @returns {?AscWord.CRunElementBase}
 */
Paragraph.prototype.GetNextRunElement = function(oParaPos)
{
	let _oParaPos = oParaPos ? oParaPos : this.Get_ParaContentPos(this.Selection.Use, false, false);

	var oRunElements = new CParagraphRunElements(_oParaPos, 1, null);
	oRunElements.SkipMath = false;

	this.GetNextRunElements(oRunElements);

	if (oRunElements.Elements.length <= 0)
		return null;

	return oRunElements.Elements[0];
};
/**
 * Get the run element preceding the cursor
 * @param {AscWord.CParagraphContentPos} [oParaPos=undefined]
 * @returns {?AscWord.CRunElementBase}
 */
Paragraph.prototype.GetPrevRunElement = function(oParaPos)
{
	let _oParaPos = oParaPos ? oParaPos : this.Get_ParaContentPos(this.Selection.Use, false, false)

	var oRunElements = new CParagraphRunElements(_oParaPos, 1, null, true);
	oRunElements.SkipMath = false;

	this.GetPrevRunElements(oRunElements);

	if (oRunElements.Elements.length <= 0)
		return null;

	return oRunElements.Elements[0];
};
/**
 * Delete the run element at the given position
 * @param {AscWord.CParagraphContentPos} oParaPos
 * @returns {boolean}
 */
Paragraph.prototype.RemoveRunElement = function(oParaPos)
{
	if (!oParaPos)
		return false;

	oParaPos = oParaPos.Copy();

	var nInRunPos = oParaPos.Get(oParaPos.GetDepth());
	oParaPos.DecreaseDepth(1);

	var oRun = this.GetClassByPos(oParaPos);
	if (oRun instanceof AscCommonWord.ParaRun)
	{
		oRun.RemoveFromContent(nInRunPos, 1, true);
		return true;
	}

	return false;
};
/**
 * Get either the current formula, or the formula located to the left or right of the cursor
 * @returns {ParaMath|null}
 */
Paragraph.prototype.getAdjacentMath = function()
{
	let math = this.GetSelectedElementsInfo().GetMath();
	if (math)
		return math;
	
	let state = this.SaveSelectionState();
	this.MoveCursorLeft(false, false);
	math = this.GetSelectedElementsInfo().GetMath();
	this.LoadSelectionState(state);
	if (math)
	{
		math.MoveCursorToEndPos();
		return math;
	}
	
	this.MoveCursorRight(false, false);
	math = this.GetSelectedElementsInfo().GetMath();
	this.LoadSelectionState(state);
	if (math)
	{
		math.MoveCursorToStartPos();
		return math;
	}
	
	return null;
};
Paragraph.prototype.MoveCursorUp = function(AddToSelect)
{
	var Result = true;
	if (true === this.Selection.Use)
	{
		var SelectionStartPos = this.Get_ParaContentPos(true, true);
		var SelectionEndPos   = this.Get_ParaContentPos(true, false);

		if (true === AddToSelect)
		{
			var LinePos = this.Get_ParaPosByContentPos(SelectionEndPos);
			var CurLine = LinePos.Line;

			if (0 == CurLine)
			{
				EndPos = this.Get_StartPos();

				// Move to the previous element of the document
				Result = false;
			}
			else
			{
				this.MoveCursorToXY(this.CurPos.RealX, CurLine - 1, true, true);
				EndPos = this.Get_ParaContentPos(false, false);
			}

			this.Selection.Use = true;
			this.Set_SelectionContentPos(SelectionStartPos, EndPos);
		}
		else
		{
			var TopPos = SelectionStartPos;
			if (SelectionStartPos.Compare(SelectionEndPos) > 0)
				TopPos = SelectionEndPos;

			var LinePos  = this.Get_ParaPosByContentPos(TopPos);
			var CurLine  = LinePos.Line;
			var CurRange = LinePos.Range;

			// Recalculate the coordinate of the TopPos point
			this.Set_ParaContentPos(TopPos, false, CurLine, CurRange);

			this.Internal_Recalculate_CurPos(true, false, false);
			this.CurPos.RealX = this.CurPos.X;
			this.CurPos.RealY = this.CurPos.Y;

			this.RemoveSelection();

			if (0 == CurLine)
			{
				return false;
			}
			else
			{
				this.MoveCursorToXY(this.CurPos.RealX, CurLine - 1, true, true);
			}
		}
	}
	else
	{
		var LinePos = this.GetCurrentParaPos();
		var CurLine = LinePos.Line;

		if (true === AddToSelect)
		{
			var StartPos = this.Get_ParaContentPos(false, false);
			var EndPos   = null;

			if (0 == CurLine)
			{
				EndPos = this.Get_StartPos();

				// Move to the previous element of the document
				Result = false;
			}
			else
			{
				this.MoveCursorToXY(this.CurPos.RealX, CurLine - 1, true, true);
				EndPos = this.Get_ParaContentPos(false, false);
			}

			this.Selection.Use = true;
			this.Set_SelectionContentPos(StartPos, EndPos);
		}
		else
		{
			if (0 == CurLine)
			{
				// Return the value false, this means that we need to move to the
				// previous element of the document content.
				return false;
			}
			else
			{
				this.MoveCursorToXY(this.CurPos.RealX, CurLine - 1, true, true);
			}
		}
	}

	return Result;
};
Paragraph.prototype.MoveCursorDown = function(AddToSelect)
{
	var Result = true;
	if (true === this.Selection.Use)
	{
		var SelectionStartPos = this.Get_ParaContentPos(true, true);
		var SelectionEndPos   = this.Get_ParaContentPos(true, false);

		if (true === AddToSelect)
		{
			var LinePos = this.Get_ParaPosByContentPos(SelectionEndPos);
			var CurLine = LinePos.Line;

			if (this.Lines.length - 1 == CurLine)
			{
				EndPos = this.Get_EndPos(true);

				// Move to the previous element of the document
				Result = false;
			}
			else
			{
				this.MoveCursorToXY(this.CurPos.RealX, CurLine + 1, true, true);
				EndPos = this.Get_ParaContentPos(false, false);
			}

			this.Selection.Use = true;
			this.Set_SelectionContentPos(SelectionStartPos, EndPos);
		}
		else
		{
			var BottomPos = SelectionEndPos;
			if (SelectionStartPos.Compare(SelectionEndPos) > 0)
				BottomPos = SelectionStartPos;

			var LinePos  = this.Get_ParaPosByContentPos(BottomPos);
			var CurLine  = LinePos.Line;
			var CurRange = LinePos.Range;

			// Recalculate the coordinate of BottomPos
			this.Set_ParaContentPos(BottomPos, false, CurLine, CurRange);

			this.Internal_Recalculate_CurPos(true, false, false);
			this.CurPos.RealX = this.CurPos.X;
			this.CurPos.RealY = this.CurPos.Y;

			this.RemoveSelection();

			if (this.Lines.length - 1 == CurLine)
			{
				return false;
			}
			else
			{
				this.MoveCursorToXY(this.CurPos.RealX, CurLine + 1, true, true);
			}
		}
	}
	else
	{
		var LinePos = this.GetCurrentParaPos();
		var CurLine = LinePos.Line;

		if (true === AddToSelect)
		{
			var StartPos = this.Get_ParaContentPos(false, false);
			var EndPos   = null;

			if (this.Lines.length - 1 == CurLine)
			{
				EndPos = this.Get_EndPos(true);

				// Move to the previous element of the document
				Result = false;
			}
			else
			{
				this.MoveCursorToXY(this.CurPos.RealX, CurLine + 1, true, true);
				EndPos = this.Get_ParaContentPos(false, false);
			}

			this.Selection.Use = true;
			this.Set_SelectionContentPos(StartPos, EndPos);
		}
		else
		{
			if (this.Lines.length - 1 == CurLine)
			{
				// Return the value false, this means that we need to move to the
				// previous element of the document content.
				return false;
			}
			else
			{
				this.MoveCursorToXY(this.CurPos.RealX, CurLine + 1, true, true);
			}
		}
	}

	return Result;
};
Paragraph.prototype.MoveCursorToEndOfLine = function(addToSelect)
{
	if (!this.IsRecalculated())
		return this.MoveCursorToEndPos(addToSelect);
	
	if (this.IsSelectionUse())
	{
		if (addToSelect)
		{
			let endPos;
			if (-1 !== this.Selection.EndLine && -1 !== this.Selection.EndRange)
				endPos = this.Get_EndRangePos2(this.Selection.EndLine, this.Selection.EndRange);
			else
				endPos = this.Get_EndRangePos(this.getSelectionEndPos()).Pos;
			
			this.Set_SelectionContentPos(this.getSelectionStartPos(), endPos, true, this.Selection.StartLine, this.Selection.StartRange, this.Selection.EndLine, this.Selection.EndRange);
		}
		else
		{
			let curPos = this.getSelectionEndPos();
			let line   = this.Selection.EndLine;
			let range  = this.Selection.EndRange;
			if (this.GetSelectDirection() < 0)
			{
				curPos = this.getSelectionStartPos();
				line   = this.Selection.StartLine;
				range  = this.Selection.StartRange;
			}
			
			if (-1 !== line && -1 !== range)
				curPos = this.Get_EndRangePos2(line, range);
			else
				curPos = this.Get_EndRangePos(curPos).Pos;
			
			this.RemoveSelection();
			this.Set_ParaContentPos(curPos, false, line, range);
		}
	}
	else
	{
		let curPos = this.getCurrentPos();
		
		let endPos = curPos;
		let line   = -1;
		let range  = -1;

		let posInfo = this.GetCurrentParaPos();
		if (posInfo.IsValid(this))
		{
			line   = posInfo.Line;
			range  = posInfo.Range;
			endPos = this.Get_EndRangePos2(line, range);
		}
		else
		{
			endPos = this.Get_EndRangePos(curPos).Pos;
		}
		
		if (addToSelect)
		{
			this.Selection.Use = true;
			this.Set_SelectionContentPos(curPos, endPos, true, line, range, line, range);
		}
		else
		{
			this.Set_ParaContentPos(endPos, false, line, range);
		}
	}
	
	// Set the current position to the end of the selection
	if (this.IsSelectionUse())
		this.Set_ParaContentPos(this.getSelectionEndPos(), false, this.Selection.EndLine, this.Selection.EndRange);
	
	this.Internal_Recalculate_CurPos(true, false, false);
	
	this.CurPos.RealX = this.CurPos.X;
	this.CurPos.RealY = this.CurPos.Y;
};
Paragraph.prototype.MoveCursorToStartOfLine = function(addToSelect)
{
	if (!this.IsRecalculated())
		return this.MoveCursorToStartPos(addToSelect);
	
	if (this.IsSelectionUse())
	{
		if (addToSelect)
		{
			let endPos;
			if (-1 !== this.Selection.EndLine && -1 !== this.Selection.EndRange)
				endPos = this.Get_StartRangePos2(this.Selection.EndLine, this.Selection.EndRange);
			else
				endPos = this.Get_StartRangePos(this.getSelectionEndPos()).Pos;
			
			this.Set_SelectionContentPos(this.getSelectionStartPos(), endPos, true, this.Selection.StartLine, this.Selection.StartRange, this.Selection.EndLine, this.Selection.EndRange);
		}
		else
		{
			let curPos = this.getSelectionStartPos();
			let line   = this.Selection.StartLine;
			let range  = this.Selection.StartRange;
			if (this.GetSelectDirection() < 0)
			{
				curPos = this.getSelectionEndPos();
				line   = this.Selection.EndLine;
				range  = this.Selection.EndRange;
			}
			
			if (-1 !== line && -1 !== range)
				curPos = this.Get_StartRangePos2(line, range);
			else
				curPos = this.Get_StartRangePos(curPos).Pos;
			
			this.RemoveSelection();
			this.Set_ParaContentPos(curPos, false, line, range);
		}
	}
	else
	{
		let curPos = this.getCurrentPos();
		
		let endPos = curPos;
		let line   = -1;
		let range  = -1;
		
		let posInfo = this.GetCurrentParaPos();
		if (posInfo.IsValid(this))
		{
			line   = posInfo.Line;
			range  = posInfo.Range;
			endPos = this.Get_StartRangePos2(line, range);
		}
		else
		{
			endPos = this.Get_StartRangePos(curPos).Pos;
		}
		
		if (addToSelect)
		{
			this.Selection.Use = true;
			this.Set_SelectionContentPos(curPos, endPos, true, line, range, line, range);
		}
		else
		{
			this.Set_ParaContentPos(endPos, false, line, range);
		}
	}
	
	// Update the current X,Y position. If there is a selection, then update by the end of the selection
	if (this.IsSelectionUse())
		this.Set_ParaContentPos(this.getSelectionEndPos(), false, this.Selection.EndLine, this.Selection.EndRange);
	
	this.Internal_Recalculate_CurPos(true, false, false);
	
	this.CurPos.RealX = this.CurPos.X;
	this.CurPos.RealY = this.CurPos.Y;
};
Paragraph.prototype.MoveCursorToStartPos = function(AddToSelect)
{
	if (true === AddToSelect)
	{
		var StartPos = null;

		if (true === this.Selection.Use)
			StartPos = this.Get_ParaContentPos(true, true);
		else
			StartPos = this.Get_ParaContentPos(false, false);

		var EndPos = this.Get_StartPos();

		this.Selection.Use   = true;
		this.Selection.Start = false;

		this.Set_SelectionContentPos(StartPos, EndPos);
	}
	else
	{
		this.RemoveSelection();

		this.CurPos.ContentPos = 0;
		this.CurPos.Line       = -1;
		this.CurPos.Range      = -1;

		if (this.Content.length > 0)
		{
			this.Content[0].MoveCursorToStartPos();
			this.Correct_ContentPos(false);
			this.Correct_ContentPos2();
		}
	}
};
Paragraph.prototype.SkipPageColumnBreaks = function()
{
	if (this.Selection.Use)
		return;

	var oRunItem = this.GetNextRunElement();
	while (oRunItem && para_NewLine === oRunItem.Type && oRunItem.IsPageOrColumnBreak())
	{
		this.MoveCursorRight();
		var oNextRunItem = this.GetNextRunElement();
		if (oNextRunItem === oRunItem)
			return;

		oRunItem = oNextRunItem;
	}
};
Paragraph.prototype.MoveCursorToEndPos = function(AddToSelect, StartSelectFromEnd)
{
	if (true === AddToSelect)
	{
		var StartPos = null;

		if (true === this.Selection.Use)
			StartPos = this.Get_ParaContentPos(true, true);
		else if (true === StartSelectFromEnd)
			StartPos = this.Get_EndPos(true);
		else
			StartPos = this.Get_ParaContentPos(false, false);

		var EndPos = this.Get_EndPos(true);

		this.Selection.Use   = true;
		this.Selection.Start = false;

		this.Set_SelectionContentPos(StartPos, EndPos);
	}
	else
	{
		if (true === StartSelectFromEnd)
		{
			this.Selection.Use   = true;
			this.Selection.Start = false;

			this.Selection.StartPos = this.Content.length - 1;
			this.Selection.EndPos   = this.Content.length - 1;

			this.CurPos.ContentPos = this.Content.length - 1;

			this.Content[this.CurPos.ContentPos].MoveCursorToEndPos(true);
		}
		else
		{
			this.RemoveSelection();

			this.CurPos.ContentPos = this.Content.length - 1;
			this.CurPos.Line       = -1;
			this.CurPos.Range      = -1;
			this.Content[this.CurPos.ContentPos].MoveCursorToEndPos();
			this.Correct_ContentPos(false);
			this.Correct_ContentPos2();
		}
	}
};
Paragraph.prototype.Cursor_MoveToNearPos = function(NearPos)
{
	this.Set_ParaContentPos(NearPos.ContentPos, true, -1, -1);

	this.Selection.Use = true;
	this.Set_SelectionContentPos(NearPos.ContentPos, NearPos.ContentPos);

	var SelectionStartPos = this.Get_ParaContentPos(true, true);
	var SelectionEndPos   = this.Get_ParaContentPos(true, false);

	if (0 === SelectionStartPos.Compare(SelectionEndPos))
		this.RemoveSelection();
};
Paragraph.prototype.MoveCursorToAnchorPos = function(oAnchorPos)
{
	this.Cursor_MoveToNearPos(oAnchorPos);
};
Paragraph.prototype.MoveCursorUpToLastRow = function(X, Y, AddToSelect)
{
	this.CurPos.RealX = X;
	this.CurPos.RealY = Y;

	// Move the cursor to the last line, to the position closest by X
	this.MoveCursorToXY(X, this.Lines.length - 1, true, true, this.Pages.length - 1);

	if (true === AddToSelect)
	{
		if (false === this.Selection.Use)
		{
			this.Selection.Use = true;
			this.Set_SelectionContentPos(this.Get_EndPos(true), this.Get_ParaContentPos(false, false));
		}
		else
		{
			this.Set_SelectionContentPos(this.Get_ParaContentPos(true, true), this.Get_ParaContentPos(false, false));
		}
	}
};
Paragraph.prototype.MoveCursorDownToFirstRow = function(X, Y, AddToSelect)
{
	this.CurPos.RealX = X;
	this.CurPos.RealY = Y;

	// Move the cursor to the first line, to the position closest by X
	this.MoveCursorToXY(X, 0, true, true, 0);

	if (true === AddToSelect)
	{
		if (false === this.Selection.Use)
		{
			this.Selection.Use = true;
			this.Set_SelectionContentPos(this.Get_StartPos(), this.Get_ParaContentPos(false, false));
		}
		else
		{
			this.Set_SelectionContentPos(this.Get_ParaContentPos(true, true), this.Get_ParaContentPos(false, false));
		}
	}
};
Paragraph.prototype.MoveCursorToDrawing = function(Id, bBefore)
{
	if (undefined === bBefore)
		bBefore = true;

	var ContentPos = new AscWord.CParagraphContentPos();

	var ContentLen = this.Content.length;

	var bFind = false;

	for (var CurPos = 0; CurPos < ContentLen; CurPos++)
	{
		var Element = this.Content[CurPos];

		ContentPos.Update(CurPos, 0);

		if (true === Element.GetPosByDrawing(Id, ContentPos, 1))
		{
			bFind = true;
			break;
		}
	}

	if (false === bFind || ContentPos.Depth <= 0)
		return;

	if (true != bBefore)
		ContentPos.Data[ContentPos.Depth - 1]++;

	this.RemoveSelection();
	this.Set_ParaContentPos(ContentPos, false, -1, -1);

	this.RecalculateCurPos(true, true, false, false);
	this.CurPos.RealX = this.CurPos.X;
	this.CurPos.RealY = this.CurPos.Y;
};
Paragraph.prototype.GetCurPosXY = function()
{
	return {X : this.CurPos.RealX, Y : this.CurPos.RealY};
};
Paragraph.prototype.IsSelectionUse = function()
{
	return this.Selection.Use;
};
Paragraph.prototype.IsSelectionToEnd = function()
{
	return this.Selection_CheckParaEnd();
};
Paragraph.prototype.IsSelectedOnlyParagraphMark = function()
{
	return (this.Selection_CheckParaEnd() && this.IsSelectionEmpty(false));
};
/**
 * The function determines the start position of the cursor in the paragraph
 */
Paragraph.prototype.Internal_GetStartPos = function()
{
	var oPos = this.Internal_FindForward(0, [para_PageNum, para_Drawing, para_Tab, para_Text, para_Space, para_NewLine, para_End, para_Math]);
	if (true === oPos.Found)
		return oPos.LetterPos;

	return 0;
};
/**
 * The function determines the end position in the paragraph
 */
Paragraph.prototype.Internal_GetEndPos = function()
{
	var Res = this.Internal_FindBackward(this.Content.length - 1, [para_End]);
	if (true === Res.Found)
		return Res.LetterPos;

	return 0;
};
Paragraph.prototype.TurnOnCorrectContent = function()
{
	this.CorrectContentFlag--;
};
Paragraph.prototype.TurnOffCorrectContent = function()
{
	this.CorrectContentFlag++;
};
Paragraph.prototype.CanCorrectContent = function()
{
	return (this.CorrectContentFlag <= 0 && this.NearPosArray.length <= 0);
};
/**
 * Correct the paragraph content
 */
Paragraph.prototype.CorrectContent = function(startPos, endPos, preserveEmptyElements)
{
	if (!this.CanCorrectContent())
		return;

	this.Correct_Content(startPos, endPos, preserveEmptyElements);

	if (this.CurPos.ContentPos >= this.Content.length - 1)
		this.MoveCursorToEndPos();
};
Paragraph.prototype.Correct_Content = function(_StartPos, _EndPos, preserveEmptyElements)
{
	if (!this.CanCorrectContent())
		return;

	// If a reference to a position is currently used in this paragraph, then we do not correct the content, so as
	// not to delete the place that the reference points to.
	if (this.NearPosArray.length >= 1)
		return;

	// In this function we correct the paragraph content:
	// 1. Paired empty runs are deleted (1 run is deleted)
	// 2. Delete empty hyperlinks, empty formulas, empty fields
	// 3. Add an empty run in a place where there is no run (for example, between two consecutive hyperlinks)

	var StartPos = ( undefined === _StartPos || null === _StartPos ? 0 : Math.max(_StartPos - 1, 0) );
	var EndPos   = ( undefined === _EndPos || null === _EndPos ? this.Content.length - 1 : Math.min(_EndPos + 1, this.Content.length - 1) );

	for (var CurPos = EndPos; CurPos >= StartPos; CurPos--)
	{
		if (CurPos === this.CurPos.ContentPos)
			continue;
		
		var CurElement = this.Content[CurPos];
		
		if (CurElement.CorrectContent)
			CurElement.CorrectContent();
		
		if (para_InlineLevelSdt === CurElement.Type && !CurElement.CanBeDeleted())
			continue;
		
		if ((para_Hyperlink === CurElement.Type
				|| para_Math === CurElement.Type
				|| para_Field === CurElement.Type
				|| (para_InlineLevelSdt === CurElement.Type && !CurElement.IsPlaceHolder()))
			&& true === CurElement.Is_Empty()
			&& true !== CurElement.Is_CheckingNearestPos()
			&& true !== preserveEmptyElements)
		{
			this.Internal_Content_Remove(CurPos);
		}
		else if (para_Run !== CurElement.Type)
		{
			if (CurPos === this.Content.length - 1 || para_Run !== this.Content[CurPos + 1].Type || CurPos === this.Content.length - 2)
				this.Internal_Content_Add(CurPos + 1, new AscWord.Run());

			// For the starting element we also check the previous one
			if (StartPos === CurPos && ( 0 === CurPos || para_Run !== this.Content[CurPos - 1].Type  ))
				this.Internal_Content_Add(CurPos, new AscWord.Run());
		}
		else
		{
			if (true !== preserveEmptyElements)
			{
				// TODO (Para_End): We do not check the second-to-last element, since we do not rely on the run with Para_End
				if (true === CurElement.Is_Empty() && (0 < CurPos || para_Run !== this.Content[CurPos].Type) && CurPos < this.Content.length - 2 && para_Run === this.Content[CurPos + 1].Type)
					this.Internal_Content_Remove(CurPos);
			}
		}
	}

	// Check that the second-to-last element is a Run
	if (1 === this.Content.length || para_Run !== this.Content[this.Content.length - 2].Type)
	{
		let run = new AscWord.Run();
		run.Set_Pr(this.TextPr.Value.Copy());
		this.Internal_Content_Add(this.Content.length - 1, run);
	}

	this.Correct_ContentPos2();
};
Paragraph.prototype.Apply_TextPr = function(TextPr, IncFontSize)
{
	// This function works on the following principle: if a selection is set, then we apply the settings to
	// the selected part, and if there is no selection, then at the current position we insert an empty run with the given settings
	// and move the cursor into this run.

	if (true === this.Selection.Use)
	{
		let selectDirection = this.GetSelectDirection();

		var StartPos = this.Selection.StartPos;
		var EndPos   = this.Selection.EndPos;

		if (StartPos === EndPos)
		{
			var NewElements = this.Content[EndPos].Apply_TextPr(TextPr, IncFontSize, false);

			if (this.Content[EndPos].IsRun())
			{
				this.RemoveSelection();
				for (let i = 0; i < NewElements.length; ++i)
				{
					if (NewElements[i])
						NewElements[i].RemoveSelection();
				}
				
				let centerPos = this.Internal_ReplaceRun(EndPos, NewElements);

				this.Selection.Use      = true;
				this.Selection.StartPos = centerPos;
				this.Selection.EndPos   = centerPos;
				this.Content[centerPos].SelectAll(selectDirection);
			}
		}
		else
		{
			var Direction = 1;
			if (StartPos > EndPos)
			{
				var Temp = StartPos;
				StartPos = EndPos;
				EndPos   = Temp;

				Direction = -1;
			}

			for (var CurPos = StartPos + 1; CurPos < EndPos; CurPos++)
			{
				this.Content[CurPos].Apply_TextPr(TextPr, IncFontSize, false);
			}

			var bCorrectContent = false;

			var NewElements = this.Content[EndPos].Apply_TextPr(TextPr, IncFontSize, false);
			if (para_Run === this.Content[EndPos].Type)
			{
				this.Internal_ReplaceRun(EndPos, NewElements);
				bCorrectContent = true;
			}

			var NewElements = this.Content[StartPos].Apply_TextPr(TextPr, IncFontSize, false);
			if (para_Run === this.Content[StartPos].Type)
			{
				this.Internal_ReplaceRun(StartPos, NewElements);
				bCorrectContent = true;
			}

			if (true === bCorrectContent)
				this.Correct_Content();
		}
	}
	else
	{
		var Pos         = this.CurPos.ContentPos;
		var Element     = this.Content[Pos];
		var NewElements = Element.Apply_TextPr(TextPr, IncFontSize, false);

		if (para_Run === Element.Type)
		{
			this.Internal_ReplaceRun(Pos, NewElements);
		}

		if (true === this.IsCursorAtEnd() && undefined === this.GetNumPr())
		{
			if (undefined === IncFontSize)
			{
				if (!TextPr.AscFill && !TextPr.AscLine && !TextPr.AscUnifill)
				{
					this.TextPr.Apply_TextPr(TextPr);
				}
				else
				{
					var EndTextPr = this.Get_CompiledPr2(false).TextPr.Copy();
					EndTextPr.Merge(this.TextPr.Value);
					if (TextPr.AscFill)
					{
						this.TextPr.Set_TextFill(AscFormat.CorrectUniFill(TextPr.AscFill, EndTextPr.TextFill, 1));
					}
					if (TextPr.AscUnifill)
					{
						this.TextPr.Set_Unifill(AscFormat.CorrectUniFill(TextPr.AscUnifill, EndTextPr.Unifill, 0));
					}
					if (TextPr.AscLine)
					{
						this.TextPr.Set_TextOutline(AscFormat.CorrectUniStroke(TextPr.AscLine, EndTextPr.TextOutline, 0));
					}
				}
			}
			else
			{
				// TODO: Once we move the TextPr change history into the CTextPr class itself, rework here
				this.TextPr.IncreaseDecreaseFontSize(IncFontSize);
			}

			// TODO (ParaEnd): Rework
			var LastElement = this.Content[this.Content.length - 1];
			if (para_Run === LastElement.Type)
				LastElement.Set_Pr(this.TextPr.Value.Copy());
		}
	}
};
/**
 * Apply the text settings to the selected part of the paragraph
 * @param {CTextPr} oTextPr
 * @param {boolean | undefined} isIncFontSize
 */
Paragraph.prototype.ApplyTextPr = function(oTextPr, isIncFontSize)
{
	return this.Apply_TextPr(oTextPr, isIncFontSize);
};
Paragraph.prototype.Internal_ReplaceRun = function(Pos, NewRuns)
{
	// Logically, we can delete the Run located at position Pos and add all runs that are not null in the NewRuns array.
	// But, according to how ParaRun.Apply_TextPr works, the array always contains exactly 3 runs (possibly null). The second run
	// is always not null. The first non-null run is the run located at position Pos.

	var LRun = NewRuns[0];
	var CRun = NewRuns[1];
	var RRun = NewRuns[2];

	// CRun is always not null
	var CenterRunPos = Pos;

	var OldSelectionStartPos = this.Selection.StartPos;
	var OldSelectionEndPos   = this.Selection.EndPos;
	var OldCurPos            = this.CurPos.ContentPos;

	if (null !== LRun)
	{
		this.Internal_Content_Add(Pos + 1, CRun);
		CenterRunPos = Pos + 1;
	}
	else
	{
		// If LRun is null, it means CRun is the very run that is already at position Pos
	}

	if (null !== RRun)
	{
		this.Internal_Content_Add(CenterRunPos + 1, RRun);
	}

	if (OldCurPos > Pos)
	{
		if (null !== LRun && null !== RRun)
			this.CurPos.ContentPos = OldCurPos + 2;
		else if (null !== RRun || null !== RRun)
			this.CurPos.ContentPos = OldCurPos + 1;
	}
	else if (OldCurPos === Pos)
	{
		this.CurPos.ContentPos = CenterRunPos;
	}
	this.CurPos.Line = -1;

	if (OldSelectionStartPos > Pos)
	{
		if (null !== LRun && null !== RRun)
			this.Selection.StartPos = OldSelectionStartPos + 2;
		else if (null !== RRun || null !== RRun)
			this.Selection.StartPos = OldSelectionStartPos + 1;
	}
	else if (OldSelectionStartPos === Pos)
	{
		if (OldSelectionEndPos > OldSelectionStartPos)
		{
			this.Selection.StartPos = Pos;
		}
		else if (OldSelectionEndPos < OldSelectionStartPos)
		{
			if (null !== LRun && null !== RRun)
				this.Selection.StartPos = Pos + 2;
			else if (null !== LRun || null !== RRun)
				this.Selection.StartPos = Pos + 1;
			else
				this.Selection.StartPos = Pos;
		}
		else
		{
			// TODO: Here we should find out the direction of the selection
			this.Selection.StartPos = Pos;

			if (null !== LRun && null !== RRun)
				this.Selection.EndPos = Pos + 2;
			else if (null !== LRun || null !== RRun)
				this.Selection.EndPos = Pos + 1;
			else
				this.Selection.EndPos = Pos;
		}
	}

	if (OldSelectionEndPos > Pos)
	{
		if (null !== LRun && null !== RRun)
			this.Selection.EndPos = OldSelectionEndPos + 2;
		else if (null !== RRun || null !== RRun)
			this.Selection.EndPos = OldSelectionEndPos + 1;
	}
	else if (OldSelectionEndPos === Pos)
	{
		if (OldSelectionEndPos > OldSelectionStartPos)
		{
			if (null !== LRun && null !== RRun)
				this.Selection.EndPos = Pos + 2;
			else if (null !== LRun || null !== RRun)
				this.Selection.EndPos = Pos + 1;
			else
				this.Selection.EndPos = Pos;
		}
		else if (OldSelectionEndPos < OldSelectionStartPos)
		{
			this.Selection.EndPos = Pos;
		}
	}

	return CenterRunPos;
};
Paragraph.prototype.CheckHyperlink = function(X, Y, CurPage)
{
	var oInfo = new CSelectedElementsInfo();
	this.GetElementsInfoByXY(oInfo, X, Y, CurPage);
	return oInfo.GetHyperlink();
};
/**
 * Add a hyperlink
 * @param {CHyperlinkProperty} HyperProps
 * @returns {?ParaHyperlink}
 */
Paragraph.prototype.AddHyperlink = function(HyperProps)
{
	var Hyperlink = null;

	if (true === this.Selection.Use)
	{
		// Create a hyperlink
		Hyperlink = new ParaHyperlink();

		// Fill the hyperlink with fields
		if (undefined !== HyperProps.Anchor && null !== HyperProps.Anchor)
		{
			Hyperlink.SetAnchor(HyperProps.Anchor);
			Hyperlink.SetValue("")
		}
		else if (undefined != HyperProps.Value && null != HyperProps.Value)
		{
			Hyperlink.SetValue(HyperProps.Value);
			Hyperlink.SetAnchor("");
		}

		if (undefined != HyperProps.ToolTip && null != HyperProps.ToolTip)
			Hyperlink.SetToolTip(HyperProps.ToolTip);

		// Split the content by the selection marks
		var StartContentPos = this.Get_ParaContentPos(true, true);
		var EndContentPos   = this.Get_ParaContentPos(true, false);

		if (StartContentPos.Compare(EndContentPos) > 0)
		{
			var Temp        = StartContentPos;
			StartContentPos = EndContentPos;
			EndContentPos   = Temp;
		}

		// If a comment falls into this area, then delete it.
		// TODO: Rework here when comments can lie in all classes (for example in Hyperlink)

		var StartPos = StartContentPos.Get(0);
		var EndPos   = EndContentPos.Get(0);

		var CommentsToDelete = {};
		for (var Pos = StartPos; Pos <= EndPos; Pos++)
		{
			var Item = this.Content[Pos];
			if (para_Comment === Item.Type)
				CommentsToDelete[Item.CommentId] = true;
		}

		if(this.LogicDocument)
		{
			for (var CommentId in CommentsToDelete)
			{
				this.LogicDocument.RemoveComment(CommentId, true, false);
			}
		}

		// Update the marks once more
		StartContentPos = this.Get_ParaContentPos(true, true);
		EndContentPos   = this.Get_ParaContentPos(true, false);

		if (StartContentPos.Compare(EndContentPos) > 0)
		{
			var Temp        = StartContentPos;
			StartContentPos = EndContentPos;
			EndContentPos   = Temp;
		}

		StartPos = StartContentPos.Get(0);
		EndPos   = EndContentPos.Get(0);

		// TODO: Once we get rid of ParaEnd, this will need to be reworked here.
		if (this.Content.length - 1 === EndPos && true === this.Selection_CheckParaEnd())
		{
			EndContentPos = this.Get_EndPos(false);
			EndPos        = EndContentPos.Get(0);
		}

		var NewElementE = this.Content[EndPos].Split(EndContentPos, 1);
		var NewElementS = this.Content[StartPos].Split(StartContentPos, 1);

		var HyperPos = 0;

		if (null !== NewElementS)
			Hyperlink.Add_ToContent(HyperPos++, NewElementS);

		for (var CurPos = StartPos + 1; CurPos <= EndPos; CurPos++)
		{
			Hyperlink.Add_ToContent(HyperPos++, this.Content[CurPos]);
		}

		if (0 === Hyperlink.Content.length)
		{
			Hyperlink.Add_ToContent(0, new ParaRun(this, false));
		}

		this.Internal_Content_Remove2(StartPos + 1, EndPos - StartPos);
		this.Internal_Content_Add(StartPos + 1, Hyperlink);

		if (null !== NewElementE)
			this.Internal_Content_Add(StartPos + 2, NewElementE);

		this.RemoveSelection();
		this.Selection.Use      = true;
		this.Selection.StartPos = StartPos + 1;
		this.Selection.EndPos   = StartPos + 1;

		Hyperlink.MoveCursorToStartPos();
		Hyperlink.SelectAll();

		// Set a special text setting
		var TextPr       = new CTextPr();
		TextPr.Color     = null;
		TextPr.Underline = null;
		TextPr.RStyle    = editor && editor.isDocumentEditor ? editor.WordControl.m_oLogicDocument.Get_Styles().GetDefaultHyperlink() : null;
		if (!this.bFromDocument)
		{
			if (editor && editor.isPdfEditor())
				TextPr.Unifill = AscFormat.CreateUniFillSchemeColorWidthTint(11, 0);
			
			TextPr.Underline = true;
		}
		Hyperlink.Apply_TextPr(TextPr, undefined, false);

		// If we are in track changes mode, then we go through the whole content of the hyperlink and
		// mark that all runs are new.
		if (this.LogicDocument && true === this.LogicDocument.IsTrackRevisions())
			Hyperlink.SetReviewType(reviewtype_Add, true);
	}
	else if (null !== HyperProps.Text && "" !== HyperProps.Text)
	{
		var ContentPos = this.Get_ParaContentPos(false, false);
		var CurPos     = ContentPos.Get(0);

		var TextPr = this.Get_TextPr(ContentPos);
		if (undefined !== HyperProps.TextPr && null !== HyperProps.TextPr)
			TextPr = HyperProps.TextPr;

		// Create a hyperlink
		Hyperlink = new ParaHyperlink();

		// Fill the hyperlink with fields
		if (undefined !== HyperProps.Anchor && null !== HyperProps.Anchor)
		{
			Hyperlink.SetAnchor(HyperProps.Anchor);
			Hyperlink.SetValue("")
		}
		else if (undefined != HyperProps.Value && null != HyperProps.Value)
		{
			Hyperlink.SetValue(HyperProps.Value);
			Hyperlink.SetAnchor("");
		}

		if (undefined != HyperProps.ToolTip && null != HyperProps.ToolTip)
			Hyperlink.SetToolTip(HyperProps.ToolTip);

		// Create a text run in the hyperlink
		var HyperRun = new ParaRun(this);

		// Add the run to the hyperlink
		Hyperlink.Add_ToContent(0, HyperRun, false);

		// Set the text settings of the run (those that were in the current position + the hyperlink style)
		if (this.bFromDocument)
		{
			var Styles = editor.WordControl.m_oLogicDocument.Get_Styles();
			HyperRun.Set_Pr(TextPr.Copy());
			HyperRun.Set_Color(undefined);
			HyperRun.SetUnderline(undefined);
			HyperRun.Set_RStyle(Styles.GetDefaultHyperlink());
		}
		else
		{
			HyperRun.Set_Pr(TextPr.Copy());
			HyperRun.Set_Color(undefined);
			HyperRun.SetUnderline(true);
			if (editor && editor.isPdfEditor())
				HyperRun.Set_Unifill(AscFormat.CreateUniFillSchemeColorWidthTint(11, 0));
		}

		// Fill the hyperlink run with text
		HyperRun.AddText(HyperProps.Text);

		// Split the current element (the right part is returned)
		var NewElement = this.Content[CurPos].Split(ContentPos, 1);

		if (null !== NewElement)
			this.Internal_Content_Add(CurPos + 1, NewElement);

		// Add the hyperlink to the paragraph content
		this.Internal_Content_Add(CurPos + 1, Hyperlink);

		// Move the cursor to the end of the hyperlink
		this.CurPos.ContentPos = CurPos + 1;
		Hyperlink.MoveCursorToEndPos(false);
	}

	this.Correct_Content();
	return Hyperlink;
};
/**
 * Change the hyperlink
 * @param {CHyperlinkProperty} HyperProps
 * @returns {boolean}
 */
Paragraph.prototype.ModifyHyperlink = function(HyperProps)
{
	var HyperPos = -1;

	if (true === this.Selection.Use)
	{
		var StartPos = this.Selection.StartPos;
		var EndPos   = this.Selection.EndPos;
		if (StartPos > EndPos)
		{
			StartPos = this.Selection.EndPos;
			EndPos   = this.Selection.StartPos;
		}

		for (var CurPos = StartPos; CurPos <= EndPos; CurPos++)
		{
			var Element = this.Content[CurPos];

			if (true !== Element.IsSelectionEmpty() && para_Hyperlink !== Element.Type)
				break;
			else if (true !== Element.IsSelectionEmpty() && para_Hyperlink === Element.Type)
			{
				if (-1 === HyperPos)
					HyperPos = CurPos;
				else
					break;
			}
		}

		if (this.Selection.StartPos === this.Selection.EndPos && para_Hyperlink === this.Content[this.Selection.StartPos].Type)
			HyperPos = this.Selection.StartPos;
	}
	else
	{
		if (para_Hyperlink === this.Content[this.CurPos.ContentPos].Type)
			HyperPos = this.CurPos.ContentPos;
	}

	if (-1 != HyperPos)
	{
		var Hyperlink = this.Content[HyperPos];

		if (undefined !== HyperProps.Anchor && null !== HyperProps.Anchor)
		{
			Hyperlink.SetAnchor(HyperProps.Anchor);
			Hyperlink.SetValue("")
		}
		else if (undefined != HyperProps.Value && null != HyperProps.Value)
		{
			Hyperlink.SetValue(HyperProps.Value);
			Hyperlink.SetAnchor("");
		}

		if (undefined != HyperProps.ToolTip && null != HyperProps.ToolTip)
			Hyperlink.SetToolTip(HyperProps.ToolTip);

		if (null != HyperProps.Text)
		{
			var TextPr = Hyperlink.Get_TextPr();

			// Delete everything that was in the hyperlink
			Hyperlink.Remove_FromContent(0, Hyperlink.Content.length);

			// Create a text run in the hyperlink
			var HyperRun = new ParaRun(this);

			// Add the run to the hyperlink
			Hyperlink.Add_ToContent(0, HyperRun, false);

			// Set the text settings of the run (those that were in the current position + the hyperlink style)
			if (this.bFromDocument)
			{
				var Styles = editor.WordControl.m_oLogicDocument.Get_Styles();
				HyperRun.Set_Pr(TextPr.Copy());
				HyperRun.Set_Color(undefined);
				HyperRun.SetUnderline(undefined);
				HyperRun.Set_RStyle(Styles.GetDefaultHyperlink());
			}
			else
			{
				HyperRun.Set_Pr(TextPr.Copy());
				HyperRun.Set_Color(undefined);
				HyperRun.Set_Unifill(AscFormat.CreateUniFillSchemeColorWidthTint(11, 0));
				HyperRun.SetUnderline(true);
			}


			// Fill the hyperlink run with text
			HyperRun.AddText(HyperProps.Text);

			// Move the cursor to the end of the hyperlink

			if (true === this.Selection.Use)
			{
				this.Selection.StartPos = HyperPos;
				this.Selection.EndPos   = HyperPos;

				Hyperlink.SelectAll();
			}
			else
			{
				this.CurPos.ContentPos = HyperPos;
				Hyperlink.MoveCursorToEndPos(false);
			}

			return true;
		}

		return false;
	}

	return false;
};
Paragraph.prototype.RemoveHyperlink = function()
{
	// First find the hyperlink that needs to be deleted
	var HyperPos = -1;

	if (true === this.Selection.Use)
	{
		var StartPos = this.Selection.StartPos;
		var EndPos   = this.Selection.EndPos;
		if (StartPos > EndPos)
		{
			StartPos = this.Selection.EndPos;
			EndPos   = this.Selection.StartPos;
		}

		for (var CurPos = StartPos; CurPos <= EndPos; CurPos++)
		{
			var Element = this.Content[CurPos];

			if (true !== Element.IsSelectionEmpty() && para_Hyperlink !== Element.Type)
				break;
			else if (true !== Element.IsSelectionEmpty() && para_Hyperlink === Element.Type)
			{
				if (-1 === HyperPos)
					HyperPos = CurPos;
				else
					break;
			}
		}

		if (this.Selection.StartPos === this.Selection.EndPos && para_Hyperlink === this.Content[this.Selection.StartPos].Type)
			HyperPos = this.Selection.StartPos;
	}
	else
	{
		if (para_Hyperlink === this.Content[this.CurPos.ContentPos].Type)
			HyperPos = this.CurPos.ContentPos;
	}

	if (-1 !== HyperPos)
	{
		var Hyperlink = this.Content[HyperPos];

		var ContentLen = Hyperlink.Content.length;

		this.Internal_Content_Remove(HyperPos);

		var TextPr       = new CTextPr();
		TextPr.RStyle    = null;
		TextPr.Underline = null;
		TextPr.Color     = null;
		TextPr.Unifill   = null;

		for (var CurPos = 0; CurPos < ContentLen; CurPos++)
		{
			var Element = Hyperlink.Content[CurPos];
			this.Internal_Content_Add(HyperPos + CurPos, Element);
			Element.Apply_TextPr(TextPr, undefined, true);
		}

		if (true === this.Selection.Use)
		{
			this.Selection.StartPos = HyperPos + Hyperlink.State.Selection.StartPos;
			this.Selection.EndPos   = HyperPos + Hyperlink.State.Selection.EndPos;
		}
		else
		{
			this.CurPos.ContentPos = HyperPos + Hyperlink.State.ContentPos;
		}

		return true;
	}

	return false;
};
Paragraph.prototype.CanAddHyperlink = function(bCheckInHyperlink)
{
	if (true === bCheckInHyperlink)
	{
		if (true === this.Selection.Use)
		{
			// If the start or end of a hyperlink, or the end of the paragraph, falls into the selection, or
			// the whole selection is inside a hyperlink, then we cannot add a new one. In
			// all other cases we allow adding.
			// Also, if the start or end of the selection falls into an element that cannot be split, then we also
			// forbid adding a hyperlink.

			var StartPos = this.Selection.StartPos;
			var EndPos   = this.Selection.EndPos;
			if (EndPos < StartPos)
			{
				StartPos = this.Selection.EndPos;
				EndPos   = this.Selection.StartPos;
			}

			if (false === this.Content[StartPos].CanSplit() || false === this.Content[EndPos].CanSplit())
				return false;

			// Check whether we are inside a hyperlink
			for (var CurPos = StartPos; CurPos <= EndPos; CurPos++)
			{
				var Element = this.Content[CurPos];
				if (para_Hyperlink === Element.Type || para_Math === Element.Type /*|| true === Element.Selection_CheckParaEnd()*/)
					return false;
			}

			return true;
		}
		else
		{
			// If we are in an element that cannot be split, then we do not allow adding a hyperlink
			if (false === this.Content[this.CurPos.ContentPos].CanSplit())
				return false;

			// Inside a hyperlink we cannot set a hyperlink
			var CurType = this.Content[this.CurPos.ContentPos].Type;
			if (para_Hyperlink === CurType || para_Math === CurType)
				return false;
			else
				return true;
		}
	}
	else
	{
		if (true === this.Selection.Use)
		{
			// If several hyperlinks or the end of the paragraph fall into the selection, then
			// return false, in all other cases true
			// Also, if the start or end of the selection falls into an element that cannot be split, then we also
			// forbid adding a hyperlink.

			var StartPos = this.Selection.StartPos;
			var EndPos   = this.Selection.EndPos;
			if (EndPos < StartPos)
			{
				StartPos = this.Selection.EndPos;
				EndPos   = this.Selection.StartPos;
			}

			if (false === this.Content[StartPos].CanSplit() || false === this.Content[EndPos].CanSplit())
				return false;

			var bHyper = false;

			for (var CurPos = StartPos; CurPos <= EndPos; CurPos++)
			{
				var Element = this.Content[CurPos];
				if ((true === bHyper && para_Hyperlink === Element.Type) || para_Math === Element.Type /*|| true === Element.Selection_CheckParaEnd()*/)
					return false;
				else if (true !== bHyper && para_Hyperlink === Element.Type)
					bHyper = true;
			}

			return true;
		}
		else
		{
			// If we are in an element that cannot be split, then we do not allow adding a hyperlink
			if (false === this.Content[this.CurPos.ContentPos].CanSplit())
				return false;

			// Inside a hyperlink we cannot set a hyperlink
			var CurType = this.Content[this.CurPos.ContentPos].Type;
			if (para_Math === CurType)
				return false;
			else
				return true;
		}
	}
};
Paragraph.prototype.IsCursorInHyperlink = function(bCheckEnd)
{
	if (true === this.Selection.Use)
		return null;

	var oInfo = new CSelectedElementsInfo();
	this.GetSelectedElementsInfo(oInfo, this.Get_ParaContentPos(false), 0);
	return oInfo.GetHyperlink();
};
Paragraph.prototype.Selection_SetStart = function(X, Y, CurPage, bTableBorder)
{
	if (true === this.Selection.Use)
		this.RemoveSelection();
	
	// Find the position in the content that we hit
	// If we start the selection inside the paragraph (without going beyond the paragraph end mark), then we allow selecting the paragraph mark,
	// otherwise, we do not select the paragraph end mark
	var SearchPosXY  = this.getSearchPosByXY(X, Y, CurPage, false, true);
	var SearchPosXY2 = this.getSearchPosByXY(X, Y, CurPage, false, false);
	
	let pos  = SearchPosXY.getPos();
	let pos2 = SearchPosXY2.getPos();
	
	this.Selection.Use            = true;
	this.Selection.Start          = true;
	this.Selection.Flag           = selectionflag_Common;
	this.Selection.StartManually  = true;
	this.Selection.StartBehindEnd = pos.Compare(pos2) > 0;
	
	let line  = SearchPosXY2.getLine();
	let range = SearchPosXY2.getRange();
	
	this.Set_ParaContentPos(pos2, true, line, range);
	this.Set_SelectionContentPos(pos2, pos2, true, line, range, line, range);
	
	if (SearchPosXY2.isNumbering())
	{
		let numPr = this.GetNumPr();
		let prevNumPr = this.GetPrChangeNumPr();
		if (numPr && numPr.IsValid())
		{
			this.Set_ParaContentPos(this.Get_StartPos(), true, -1, -1);
			this.Parent.SelectNumbering(numPr, this);
		}
		else if (prevNumPr && prevNumPr.IsValid())
		{
			this.Set_ParaContentPos(this.Get_StartPos(), true, -1, -1);
			this.Parent.SelectNumberingSingleParagraph(this);
		}
	}
	
	let logicDocument = this.GetLogicDocument();
	if (logicDocument)
	{
		if (logicDocument.IsParagraphSelection())
		{
			this.SelectAll(1);
			this.Selection.Start          = true;
			this.Selection.StartManually  = true;
			this.Selection.EndManually    = true;
			this.Selection.StartBehindEnd = false;
		}
		else if (logicDocument.IsWordSelection())
		{
			this._SelectCurrentWord();
			this.Selection.EndManually = true;
		}
	}
};
/**
 * This function can be used both while moving and when finally setting the selection.
 * If bEnd = true, then this is the end of the selection.
 */
Paragraph.prototype.Selection_SetEnd = function(X, Y, CurPage, MouseEvent, bTableBorder)
{
	var PagesCount = this.Pages.length;

	var isFixedForm = this.IsInFixedForm();
	
	let logicDocument = this.GetLogicDocument();

	// In footnotes ExtendToPos cannot be done, see the note in CFootnotesController.prototype.EndSelection
	if (!isFixedForm
		&& this.bFromDocument
		&& logicDocument
		&& true === logicDocument.CanEdit()
		&& null === this.Parent.IsHdrFtr(true)
		&& !this.Parent.IsFootnote()
		&& null == this.Get_DocumentNext()
		&& CurPage >= PagesCount - 1
		&& Y > this.Pages[PagesCount - 1].Bounds.Bottom
		&& MouseEvent.ClickCount >= 2)
		return this.Parent.Extend_ToPos(X, Y);

	// Update the cursor position
	this.CurPos.RealX = X;
	this.CurPos.RealY = Y;

	this.Selection.EndManually = true;
	
	// Find the position in the content that we hit (for a selection we search beyond the paragraph mark too, for the cursor only before it)
	var SearchPosXY  = this.getSearchPosByXY(X, Y, CurPage, false, !this.Selection.StartBehindEnd, true);
	var SearchPosXY2 = this.getSearchPosByXY(X, Y, CurPage, false, false, true);
	
	let pos  = SearchPosXY.getPos();
	let pos2 = SearchPosXY2.getPos();
	
	let startPos = this.Get_ParaContentPos(true, true);
	
	if (logicDocument && logicDocument.IsWordSelection())
		pos = this.getClosestWordPos(pos, SearchPosXY2.getLine(), SearchPosXY2.getRange());
	
	// Set the current cursor position at the found place
	if (!logicDocument || !logicDocument.IsWordSelection())
		this.Set_ParaContentPos(pos2, true, SearchPosXY2.getLine(), SearchPosXY2.getRange());

	if (!isFixedForm
		&& !this.Parent.IsFootnote()
		&& this.extendLastLineToXY(X, Y, CurPage, MouseEvent))
		return;
	
	// Set the selection
	this.Set_SelectionContentPos(startPos, pos, true, this.Selection.StartLine, this.Selection.StartRange, SearchPosXY2.getLine(), SearchPosXY2.getRange());
	
	if (logicDocument && logicDocument.IsWordSelection())
		this.checkWordSelection();
	
	if (logicDocument && logicDocument.IsParagraphSelection())
		this.SelectAll(logicDocument.GetSelectDirection());
	
	if (!this.GetPlaceHolderObject())
		this.CheckSmartSelection();

	var SelectionStartPos = this.Get_ParaContentPos(true, true);
	var SelectionEndPos   = this.Get_ParaContentPos(true, false);
	
	if (0 === SelectionStartPos.Compare(SelectionEndPos) && AscCommon.g_mouse_event_type_up === MouseEvent.Type)
	{
		let isResetTextSelectionType = true;
		var oInfo = new CSelectedElementsInfo();
		this.GetSelectedElementsInfo(oInfo);
		var oField = oInfo.GetField();
		var oSdt   = oInfo.GetInlineLevelSdt();
		let oMath  = oInfo.GetMath();
		
		let oForm = null;
		if (oSdt && oSdt.IsForm() && logicDocument && logicDocument.IsDocumentEditor() && logicDocument.IsFillingFormMode())
			oForm = oSdt;
		
		if (oSdt && oSdt.IsPlaceHolder())
		{
			oSdt.SelectAll(1);
			oSdt.SelectThisElement(1);
		}
		else if (oField && AscWord.fieldtype_FORMTEXT === oField.Get_FieldType())
		{
			oField.SelectAll(1);
			oField.SelectThisElement(1);
		}
		else if (oSdt && oSdt.IsCheckBox())
		{
			this.RemoveSelection();
		}
		else if (oMath && oMath.IsMathContentPlaceholder())
		{
			oMath.SelectAllInCurrentMathContent();
		}
		else
		{
			isResetTextSelectionType = false;
			var ClickCounter = MouseEvent.ClickCount % 2;
			
			if (1 >= MouseEvent.ClickCount)
			{
				// Remove the selection. The cursor position need not be set, since it is already set to the end of the selection
				if (this.Selection.Flag !== selectionflag_Numbering && this.Selection.Flag !== selectionflag_NumberingCur)
					this.RemoveSelection();
			}
			else if (0 == ClickCounter)
			{
				// Select the word we are in
				var SearchPosS = new CParagraphSearchPos();
				var SearchPosE = new CParagraphSearchPos();
				
				this.Get_WordEndPos(SearchPosE, pos);
				this.Get_WordStartPos(SearchPosS, SearchPosE.Pos);
				
				var StartPos = (true === SearchPosS.Found ? SearchPosS.Pos : this.Get_StartPos());
				var EndPos   = (true === SearchPosE.Found ? SearchPosE.Pos : this.Get_EndPos(false));
				
				if (oForm)
				{
					let oFormStartPos = oForm.GetStartPosInParagraph();
					let oFormEndPos   = oForm.GetEndPosInParagraph();
					
					let oMainForm = oForm.GetMainForm();
					if (oForm !== oMainForm && !oForm.IsComplexForm())
					{
						StartPos = oFormStartPos;
						EndPos   = oFormEndPos;
					}
					else
					{
						if (oFormStartPos.Compare(StartPos) > 0)
							StartPos = oFormStartPos;
						
						if (oFormEndPos.Compare(EndPos) < 0)
							EndPos = oFormEndPos;
					}
				}
				
				this.Selection.Use = true;
				this.Set_SelectionContentPos(StartPos, EndPos);
			}
			else // ( 1 == ClickCounter % 2 )
			{
				if (oForm)
				{
					oForm = oForm.GetMainForm();
					oForm.SelectAll(1);
					oForm.SelectThisElement(1);
				}
				else
				{
					// Select the entire paragraph
					this.SelectAll(1);
				}
			}
		}
		
		if (isResetTextSelectionType && logicDocument)
			logicDocument.ResetTextSelectionType();
	}
};
Paragraph.prototype._getWordPos = function(contentPos)
{
	let endMarkPos = this.Get_EndPos(true);
	if (0 === endMarkPos.Compare(contentPos))
	{
		return {
			start : contentPos,
			end   : contentPos
		};
	}
	
	var SearchPosS = new CParagraphSearchPos();
	var SearchPosE = new CParagraphSearchPos();
	
	this.Get_WordEndPos(SearchPosE, contentPos, true);
	let endPos = (true === SearchPosE.Found ? SearchPosE.Pos : this.Get_EndPos(false));

	this.Get_WordStartPos(SearchPosS, endPos);
	let startPos = (true === SearchPosS.Found ? SearchPosS.Pos : this.Get_StartPos());
	
	let form = this.GetSelectedElementsInfo().GetForm();
	let logicDocument = form ? this.GetLogicDocument() : null;
	if (form && logicDocument && logicDocument.IsDocumentEditor() && logicDocument.IsFillingFormMode()	)
	{
		let formStartPos = form.GetStartPosInParagraph();
		let formEndPos   = form.GetEndPosInParagraph();
		
		let mainForm = form.GetMainForm();
		if (form !== mainForm && !form.IsComplexForm())
		{
			startPos = formStartPos;
			endPos   = formEndPos;
		}
		else
		{
			if (formStartPos.Compare(startPos) > 0)
				startPos = formStartPos;
			
			if (formEndPos.Compare(endPos) < 0)
				endPos = formEndPos;
		}
	}
	
	return {
		start : startPos,
		end   : endPos
	};
};
Paragraph.prototype.getClosestWordPos = function(contentPos, line, range)
{
	let curPos = this.Get_ParaContentPos(false);
	
	let state = this.SaveSelectionState();
	this.RemoveSelection();
	
	this.Set_ParaContentPos(contentPos, false, line, range);
	
	let curXY = this.GetCalculatedCurPosXY();
	
	let wordPos = this._getWordPos(contentPos);
	
	let result = wordPos.start;
	if (contentPos.Compare(curPos) >= 0)
	{
		this.Set_ParaContentPos(wordPos.start, false, line, range);
		let startXY = this.GetCalculatedCurPosXY();
		if (curXY.X - startXY.X > AscWord.EPSILON)
			result = wordPos.end;
	}
	
	this.LoadSelectionState(state);
	return result;
};
Paragraph.prototype.checkWordSelection = function(_startPos, _endPos)
{
	let logicDocument = this.GetLogicDocument();
	if (!logicDocument || this !== logicDocument.GetCurrentParagraph(false, false, {StartInSelection : true}))
		return;
	
	let startPos = _startPos ? _startPos : this.Get_ParaContentPos(true, true);
	let endPos   = _endPos ? _endPos : this.Get_ParaContentPos(true, false);
	
	let curPos = this.Get_ParaContentPos(false);
	
	if (endPos.Compare(curPos) <= 0 && startPos.Compare(curPos) <= 0)
	{
		let wordPos = this._getWordPos(curPos);
		this.Set_SelectionContentPos(wordPos.end, endPos);
	}
	else if (endPos.Compare(curPos) > 0 && startPos.Compare(curPos) > 0)
	{
		let wordPos = this._getWordPos(curPos);
		this.Set_SelectionContentPos(wordPos.start, endPos);
	}
};
Paragraph.prototype.extendLastLineToXY = function(x, y, curPage, mouseEvent)
{
	if ((!this.IsEmpty() && !this.getSearchPosByXY(x, y, curPage, false, true, true).isBeyondEnd()))
		return false;
	
	let lastLine  = this.Lines.length ? this.Lines[this.Lines.length - 1] : null;
	let lastRange = lastLine && lastLine.Ranges.length ? lastLine.Ranges[lastLine.Ranges.length - 1] : null;
	let lastPage  = this.Pages.length ? this.Pages[this.Pages.length - 1] : null;
	if (!lastRange
		|| mouseEvent.ClickCount < 2
		|| curPage !== this.Pages.length - 1
		|| x <= lastRange.W
		|| y > lastPage.Bounds.Bottom)
		return false;
	
	let logicDocument = this.GetLogicDocument();
	if (!logicDocument || !logicDocument.IsDocumentEditor())
		return false;

	if (logicDocument.IsSelectionLocked(AscCommon.changestype_None, {
			Type      : AscCommon.changestype_2_Element_and_Type,
			Element   : this,
			CheckType : AscCommon.changestype_Paragraph_Content
		}))
		return false;
	
	logicDocument.StartAction(AscDFH.historydescription_Document_ParagraphExtendToPos);
	logicDocument.GetHistory().Set_Additional_ExtendDocumentToPos();
	
	if (this.extendLastLineToPos(x))
	{
		this.RemoveSelection();
		this.MoveCursorToEndPos();
		this.Document_SetThisElementCurrent(true);
		logicDocument.Recalculate();
	}
	
	logicDocument.FinalizeAction();
	return true;
};
Paragraph.prototype.StopSelection = function()
{
	this.Selection.Start = false;
};
Paragraph.prototype.updateSelectionLineInfo = function()
{
	if (!this.IsSelectionUse())
		return;
	
	let direction = this.GetSelectDirection();
	
	let leftPos  = direction > 0 ? this.getSelectionStartPos() : this.getSelectionEndPos();
	let rightPos = direction > 0 ? this.getSelectionEndPos() : this.getSelectionStartPos();
	
	let leftInfo  = this.getLineInfoByPos(leftPos, 1);
	let rightInfo = this.getLineInfoByPos(rightPos, -1);
	
	if (direction > 0)
	{
		this.Selection.StartLine  = leftInfo.Line;
		this.Selection.StartRange = leftInfo.Range;
		this.Selection.EndLine    = rightInfo.Line;
		this.Selection.EndRange   = rightInfo.Range;
	}
	else
	{
		this.Selection.EndLine    = leftInfo.Line;
		this.Selection.EndRange   = leftInfo.Range;
		this.Selection.StartLine  = rightInfo.Line;
		this.Selection.StartRange = rightInfo.Range;
	}
};
Paragraph.prototype.CheckSmartSelection = function()
{
	// TODO: Add smart word selection when implementing
	this.CheckSmartParagraphSelection();
};
/**
 * If specified and whole paragraph is selected, add paragraph mark to selection
 */
Paragraph.prototype.CheckSmartParagraphSelection = function()
{
	let logicDocument = this.GetLogicDocument();
	if (!this.Selection.Use
		|| !logicDocument
		|| !logicDocument.IsDocumentEditor()
		|| !logicDocument.IsSmartParagraphSelection()
		|| this.IsEmpty())
		return;
	
	let direction = this.GetSelectDirection();
	
	let startPos = this.Get_ParaContentPos(true, direction > 0, false);
	let endPos   = this.Get_ParaContentPos(true, direction < 0, false);
	
	if (0 === startPos.Compare(endPos))
		return;
	
	// TODO: Need to replace with the functions GetPrevVisibleElement/GetNextVisibleElement
	//       because an empty MathEquation returns nothing
	//       although it is already a visual object by itself
	
	let runElements = new CParagraphRunElements(startPos, 1, null, true);
	runElements.SetSkipMath(false);
	this.GetPrevRunElements(runElements);
	if (runElements.GetElements().length)
		return;
	
	runElements = new CParagraphRunElements(endPos, 1, null, true)
	runElements.SetSkipMath(false);
	this.GetNextRunElements(runElements);
	let nextElements = runElements.GetElements();
	if (nextElements.length && !nextElements[0].IsParaEnd())
		return;
	
	endPos = this.GetEndPos(true);
	if (direction > 0)
		this.SetSelectionContentPos(startPos, endPos, false);
	else
		this.SetSelectionContentPos(endPos, startPos, false);
};
Paragraph.prototype.RemoveSelection = function()
{
	if (true === this.Selection.Use)
	{
		var StartPos = this.Selection.StartPos;
		var EndPos   = this.Selection.EndPos;

		if (StartPos > EndPos)
		{
			StartPos = this.Selection.EndPos;
			EndPos   = this.Selection.StartPos;
		}

		StartPos = Math.max(0, StartPos);
		EndPos   = Math.min(this.Content.length - 1, EndPos);

		for (var CurPos = StartPos; CurPos <= EndPos; CurPos++)
		{
			this.Content[CurPos].RemoveSelection();
		}
	}

	this.Selection.Use      = false;
	this.Selection.Start    = false;
	this.Selection.Flag     = selectionflag_Common;
	this.Selection.StartPos = 0;
	this.Selection.EndPos   = 0;
};
(function()
{
	function drawSelectionOnPage(drawingDocument, clipInfo, page, x, y, w, h, draw2)
	{
		if (clipInfo)
		{
			let x0 = clipInfo.correctX0(x);
			let x1 = clipInfo.correctX1(x + w)
			let y0 = clipInfo.correctY0(y);
			let y1 = clipInfo.correctY1(y + h);
			x      = x0;
			w      = Math.max(0, x1 - x0)
			y      = y0;
			h      = Math.max(0, y1 - y0);
		}
		
		if (w < 0.001 || h < 0.001)
			return;
		
		if (draw2)
			drawingDocument.AddPageSelection2(page, x, y, w, h);
		else
			drawingDocument.AddPageSelection(page, x, y, w, h);
	}
	AscWord.drawSelectionOnPage = drawSelectionOnPage;
})();
Paragraph.prototype.DrawSelectionOnPage = function(CurPage, clipInfo)
{
	if (!this.IsRecalculated())
		return;
	
	if (true !== this.Selection.Use)
		return;
	
	let drawingDocument = this.getDrawingDocument();
	if (!drawingDocument)
		return;
	
	if (CurPage < 0 || CurPage >= this.Pages.length)
		return;

	var PageAbs = this.GetAbsolutePage(CurPage);

	if (0 === CurPage && this.Pages[0].EndLine < 0)
		return;
	
	var oLogicDocument = this.GetLogicDocument();
	var isFillingForm  = oLogicDocument ? oLogicDocument.IsFillingFormMode() : false;

	var oFillingCC = null;
	if (isFillingForm || this.IsInFixedForm())
	{
		var oInfo = new CSelectedElementsInfo();
		this.GetSelectedElementsInfo(oInfo);
		oFillingCC = oInfo.GetInlineLevelSdt();
	}

	switch (this.Selection.Flag)
	{
		case selectionflag_Common:
		{
			// Apply the highlight
			var StartPos = this.Selection.StartPos;
			var EndPos   = this.Selection.EndPos;

			if (StartPos > EndPos)
			{
				StartPos = this.Selection.EndPos;
				EndPos   = this.Selection.StartPos;
			}
			
			var _StartLine = this.Pages[CurPage].StartLine;
			var _EndLine   = this.Pages[CurPage].EndLine;

			if (StartPos > this.Lines[_EndLine].Get_EndPos() || EndPos < this.Lines[_StartLine].Get_StartPos())
				return;
			else
			{
				StartPos = Math.max(StartPos, this.Lines[_StartLine].Get_StartPos());
				EndPos   = Math.min(EndPos, ( _EndLine !== this.Lines.length - 1 ? this.Lines[_EndLine].Get_EndPos() : this.Content.length - 1 ));
			}
			
			let selectionStart = StartPos;
			let selectionEnd   = EndPos;
			
			let isInline = this.IsInline();
			
			let drawSelectionState = new AscWord.ParagraphDrawSelectionState(this);
			drawSelectionState.resetPage(CurPage);
			for (let iLine = _StartLine; iLine <= _EndLine; ++iLine)
			{
				let line = this.Lines[iLine];
				drawSelectionState.resetLine(iLine);
				
				for (let iRange = 0, rangeCount = line.Ranges.length; iRange < rangeCount; ++iRange)
				{
					let range = line.Ranges[iRange];
					
					let rangeStart = range.StartPos;
					let rangeEnd   = range.EndPos;
					
					// If the intersection with the selection is empty, then skip this segment
					if (selectionStart > rangeEnd || selectionEnd < rangeStart)
						continue;
					
					drawSelectionState.beginRange(iRange);
					
					for (let pos = rangeStart; pos <= rangeEnd; ++pos)
					{
						this.Content[pos].drawSelectionInRange(iLine, iRange, drawSelectionState);
					}
					
					drawSelectionState.endRange();
					
					let anchored = drawSelectionState.getAnchoredObjects();
					for (let index = 0; index < anchored.length; ++index)
					{
						anchored[index].Draw_Selection();
					}
					
					let selectionRanges = drawSelectionState.getSelectionRanges();
					for (let iSel = 0; iSel < selectionRanges.length; ++iSel)
					{
						let _x = selectionRanges[iSel].x;
						let _w = selectionRanges[iSel].w;
						let _y = selectionRanges[iSel].y;
						let _h = selectionRanges[iSel].h;
						
						if (!isInline && this.CalculatedFrame)
						{
							var Frame_X_min = this.CalculatedFrame.L2;
							var Frame_Y_min = this.CalculatedFrame.T2;
							var Frame_X_max = this.CalculatedFrame.L2 + this.CalculatedFrame.W2;
							var Frame_Y_max = this.CalculatedFrame.T2 + this.CalculatedFrame.H2;
							
							_x = Math.min(Math.max(Frame_X_min, _x), Frame_X_max);
							_y = Math.min(Math.max(Frame_Y_min, _y), Frame_Y_max);
							_w = Math.min(_w, Frame_X_max - _x);
							_h = Math.min(_h, Frame_Y_max - _y);
						}
						
						if (oFillingCC)
						{
							var arrRects = oFillingCC.IntersectWithRect(_x, _y, _w, _h, PageAbs);
							for (var nIndex = 0, nCount = arrRects.length; nIndex < nCount; ++nIndex)
							{
								var oRect = arrRects[nIndex];
								
								AscWord.drawSelectionOnPage(drawingDocument, clipInfo, PageAbs, oRect.X, oRect.Y, oRect.W, oRect.H);
							}
						}
						else
						{
							AscWord.drawSelectionOnPage(drawingDocument, clipInfo, PageAbs, _x, _y, _w, _h);
						}
					}
				}
			}
			break;
		}
		case selectionflag_Numbering:
		case selectionflag_NumberingCur:
		{
			var ParaNum      = this.Numbering;
			var NumberingRun = ParaNum.Run;

			if (null === NumberingRun)
				break;

			var CurLine  = ParaNum.Line;
			var CurRange = ParaNum.Range;

			if (CurLine < this.Pages[CurPage].StartLine || CurLine > this.Pages[CurPage].EndLine)
				break;

			var SelectY = this.Lines[CurLine].Top + this.Pages[CurPage].Y;
			var SelectX = this.Lines[CurLine].Ranges[CurRange].XVisible;
			var SelectW = ParaNum.WidthVisible;
			var SelectH = this.Lines[CurLine].Bottom - this.Lines[CurLine].Top;
			
			let SelectX2 = SelectX;
			let SelectW2 = ParaNum.WidthNum;

			let numLvl    = null;
			let numPr     = this.GetNumPr();
			let prevNumPr = this.GetPrChangeNumPr();
			if (numPr)
				numLvl = this.Parent.GetNumbering().GetNum(numPr.NumId).GetLvl(numPr.Lvl);
			else if (prevNumPr)
				numLvl = this.Parent.GetNumbering().GetNum(prevNumPr.NumId).GetLvl(undefined !== prevNumPr.Lvl && null !== prevNumPr.Lvl ? prevNumPr.Lvl : 0);
			
			if (!numLvl)
				break;
			
			let numJc = numLvl.GetJc();
			
			if (this.isRtlDirection())
			{
				let xEnd = this.Lines[CurLine].Ranges[CurRange].XEndVisible;
				SelectX = xEnd - ParaNum.WidthVisible;
				if (AscCommon.align_Center === numJc)
				{
					SelectW  = ParaNum.WidthVisible + ParaNum.WidthNum / 2;
					SelectX2 = xEnd - ParaNum.WidthNum / 2;
				}
				else if (AscCommon.align_Right === numJc)
				{
					SelectW  = ParaNum.WidthVisible + ParaNum.WidthNum;
					SelectX2 = xEnd;
				}
				else // if (AscCommon.align_Left === numJc)
				{
					SelectW  = ParaNum.WidthVisible;
					SelectX2 = xEnd - ParaNum.WidthNum;
				}
			}
			else
			{
				let xStart = this.Lines[CurLine].Ranges[CurRange].XVisible;
				if (AscCommon.align_Center === numJc)
				{
					SelectX = xStart - ParaNum.WidthNum / 2;
					SelectW = ParaNum.WidthVisible + ParaNum.WidthNum / 2;
				}
				else if (AscCommon.align_Right === numJc)
				{
					SelectX = xStart - ParaNum.WidthNum;
					SelectW = ParaNum.WidthVisible + ParaNum.WidthNum;
				}
				else // if (AscCommon.align_Left === numJc)
				{
					SelectX = xStart;
					SelectW = ParaNum.WidthVisible;
				}
				SelectX2 = SelectX;
			}
			
			AscWord.drawSelectionOnPage(drawingDocument, clipInfo, PageAbs, SelectX, SelectY, SelectW, SelectH);
			
			if (selectionflag_NumberingCur === this.Selection.Flag && drawingDocument.AddPageSelection2)
				AscWord.drawSelectionOnPage(drawingDocument, clipInfo, PageAbs, SelectX2, SelectY, SelectW2, SelectH, true);
			
			break;
		}
	}
};
/**
 * Select the word where the selection is
 * @returns {boolean} return whether a word is selected
 */
Paragraph.prototype.SelectCurrentWord = function()
{
	let logicDocument = this.GetLogicDocument();
	
	if (logicDocument)
		logicDocument.RemoveSelection();
	else
		this.RemoveSelection();
	
	this._SelectCurrentWord();
	this.Selection.Use = true;
	this.Document_SetThisElementCurrent(false);

	if (logicDocument)
		logicDocument.SetTextSelectionType(AscWord.TEXT_SELECTION_TYPE.Word);
};
Paragraph.prototype._SelectCurrentWord = function()
{
	var oCurPos = this.Get_ParaContentPos(false, false)
	
	// Select the word we are in
	var SearchPosS = new CParagraphSearchPos();
	var SearchPosE = new CParagraphSearchPos();
	
	this.Get_WordEndPos(SearchPosE, oCurPos);
	this.Get_WordStartPos(SearchPosS, SearchPosE.Pos);
	
	var StartPos = (true === SearchPosS.Found ? SearchPosS.Pos : this.Get_StartPos());
	var EndPos   = (true === SearchPosE.Found ? SearchPosE.Pos : this.Get_EndPos(false));
	
	this.Set_SelectionContentPos(StartPos, EndPos);
};
Paragraph.prototype.Selection_CheckParaEnd = function()
{
	if (true !== this.Selection.Use)
		return false;

	var EndPos = ( this.Selection.StartPos > this.Selection.EndPos ? this.Selection.StartPos : this.Selection.EndPos );

	return this.Content[EndPos].Selection_CheckParaEnd();
};
Paragraph.prototype.CheckPosInSelection = function(X, Y, CurPage, NearPos)
{
	if (undefined !== NearPos)
	{
		if (this === NearPos.Paragraph && ((true === this.Selection.Use && true === this.Selection_CheckParaContentPos(NearPos.ContentPos)) || true === this.ApplyToAll))
			return true;

		return false;
	}
	else
	{
		if (CurPage < 0 || CurPage >= this.Pages.length || true != this.Selection.Use)
			return false;

		let searchPosXY = this.getSearchPosByXY(X, Y, CurPage, false, true, false);
		if (searchPosXY.isInTextByX())
			return this.Selection_CheckParaContentPos(searchPosXY.getInTextPos());
		
		return false;
	}
};
/**
 * Check whether the given position is inside the selection. Comparing the start and end positions with the given one differs
 * from how this function works, for example in formulas.
 * @param ContentPos The given position in the paragraph.
 */
Paragraph.prototype.Selection_CheckParaContentPos = function(ContentPos)
{
	var CurPos = ContentPos.Get(0);

	if (this.Selection.StartPos <= CurPos && CurPos <= this.Selection.EndPos)
		return this.Content[CurPos].Selection_CheckParaContentPos(ContentPos, 1, this.Selection.StartPos === CurPos, CurPos === this.Selection.EndPos);
	else if (this.Selection.EndPos <= CurPos && CurPos <= this.Selection.StartPos)
		return this.Content[CurPos].Selection_CheckParaContentPos(ContentPos, 1, this.Selection.EndPos === CurPos, CurPos === this.Selection.StartPos);

	return false;
};
Paragraph.prototype.Selection_CalculateTextPr = function()
{
	if (true === this.Selection.Use || true === this.ApplyToAll)
	{
		var StartPos = this.Selection.StartPos;
		var EndPos   = this.Selection.EndPos;

		if (true === this.ApplyToAll)
		{
			StartPos = 0;
			EndPos   = this.Content.length - 1;
		}

		if (StartPos > EndPos)
		{
			var Temp = EndPos;
			EndPos   = StartPos;
			StartPos = Temp;
		}

		if (EndPos >= this.Content.length)
			EndPos = this.Content.length - 1;
		if (StartPos < 0)
			StartPos = 0;

		if (StartPos == EndPos)
			return this.Internal_CalculateTextPr(StartPos);

		while (this.Content[StartPos].Type == para_TextPr)
			StartPos++;

		var oEnd = this.Internal_FindBackward(EndPos - 1, [para_Text, para_Space]);

		if (oEnd.Found)
			EndPos = oEnd.LetterPos;
		else
		{
			while (this.Content[EndPos].Type == para_TextPr)
				EndPos--;
		}

		// Calculate the style at the start of the selection
		var TextPr_start = this.Internal_CalculateTextPr(StartPos);
		var TextPr_vis   = TextPr_start;

		for (var Pos = StartPos + 1; Pos < EndPos; Pos++)
		{
			var Item = this.Content[Pos];
			if (para_TextPr == Item.Type && Pos < this.Content.length - 1 && para_TextPr != this.Content[Pos + 1].Type)
			{
				// Calculate the settings at this position
				var TextPr_cur = this.Internal_CalculateTextPr(Pos);
				TextPr_vis     = TextPr_vis.Compare(TextPr_cur);
			}
		}

		return TextPr_vis;
	}
	else
		return new CTextPr();
};
Paragraph.prototype.Selection_SelectNumbering = function()
{
	if (undefined != this.GetNumPr())
	{
		this.Selection.Use  = true;
		this.Selection.Flag = selectionflag_Numbering;
	}
};
Paragraph.prototype.SelectNumbering = function(isCurrent, isForce)
{
	if (this.HaveNumbering() || isForce)
	{
		this.Selection.Use  = true;
		this.Selection.Flag = isCurrent ? selectionflag_NumberingCur : selectionflag_Numbering;
	}
};
Paragraph.prototype.SetSelectionUse = function(isUse)
{
	if (true === isUse)
		this.Selection.Use = true;
	else
		this.RemoveSelection();
};
/**
 * Set the start/end of the selection to the start/end of the paragraph
 */
Paragraph.prototype.SetSelectionToBeginEnd = function(isSelectionStart, isStartPos)
{
	let contentPos = isStartPos ? this.Get_StartPos() : this.Get_EndPos(true);
	
	let logicDocument = this.GetLogicDocument();
	if (logicDocument)
	{
		if (logicDocument.IsParagraphSelection())
		{
			let direction = isSelectionStart === isStartPos ? 1 : -1;
			this.SelectAll(direction);
			return;
		}
		else if (logicDocument.IsWordSelection())
		{
			if (isSelectionStart)
				this.checkWordSelection(contentPos, null);
			else
				this.checkWordSelection(null, contentPos);
		}
	}
	
	
	if (isSelectionStart)
	{
		this.Selection.StartManually  = false;
		this.Selection.StartBehindEnd = false;
		
		this.Set_SelectionContentPos(contentPos, this.Get_ParaContentPos(true, false));
		
		if (logicDocument && (logicDocument.IsWordSelection() || logicDocument.IsParagraphSelection()))
		{
			let curPos = isStartPos ? this.Get_StartPos() : this.Get_EndPos(false);
			this.Set_ParaContentPos(curPos, true, -1, -1);
		}
	}
	else
	{
		this.Selection.EndManually = false;
		this.Set_SelectionContentPos(this.Get_ParaContentPos(true, true), contentPos);
	}
	
	this.CheckSmartSelection();
};
/**
 * @param direction {AscWord.Direction}
 */
Paragraph.prototype.SelectAll = function(direction)
{
	this.Selection.Use = true;
	
	let startPos, endPos, curPos;
	if (AscWord.Direction.BACKWARD === direction)
	{
		startPos = this.Get_EndPos(true);
		endPos   = this.Get_StartPos();
		curPos   = endPos;
	}
	else
	{
		startPos = this.Get_StartPos();
		endPos   = this.Get_EndPos(true);
		curPos   = this.Get_EndPos(false);
	}
	
	this.Selection.StartManually  = false;
	this.Selection.EndManually    = false;
	this.Selection.StartBehindEnd = false;
	
	this.Set_ParaContentPos(curPos, true, -1, -1);
	this.Set_SelectionContentPos(startPos, endPos);
};
Paragraph.prototype.Select_Math = function(ParaMath)
{
	for (var nPos = 0, nCount = this.Content.length; nPos < nCount; nPos++)
	{
		if (this.Content[nPos] === ParaMath)
		{
			this.Selection.Use            = true;
			this.Selection.StartManually  = false;
			this.Selection.EndManually    = false;
			this.Selection.StartBehindEnd = false;
			this.Selection.StartPos       = nPos;
			this.Selection.EndPos         = nPos;
			this.Selection.Flag           = selectionflag_Common;

			this.Document_SetThisElementCurrent(false);
			return;
		}
	}
};
Paragraph.prototype.GetSelectionBounds = function()
{
	if (!this.IsRecalculated())
	{
		return {
			Start     : {X : 0, Y : 0, W : 0, H : 0, Page : 0},
			End       : {X : 0, Y : 0, W : 0, H : 0, Page : 0},
			Direction : 1
		};
	}

	var BeginRect = null;
	var EndRect   = null;

	var StartPage = 0, EndPage = 0;
	var _StartX   = null, _StartY = null, _EndX = null, _EndY = null;
	if (true === this.Selection.Use)
	{
		var StartPos = this.Selection.StartPos;
		var EndPos   = this.Selection.EndPos;

		if (StartPos > EndPos)
		{
			StartPos = this.Selection.EndPos;
			EndPos   = this.Selection.StartPos;
		}

		var LinesCount = this.Lines.length;
		var StartLine  = -1;
		var EndLine    = -1;

		for (var CurLine = 0; CurLine < LinesCount; CurLine++)
		{
			if (-1 === StartLine && StartPos >= this.Lines[CurLine].Get_StartPos() && StartPos <= this.Lines[CurLine].Get_EndPos())
				StartLine = CurLine;

			if (EndPos >= this.Lines[CurLine].Get_StartPos() && EndPos <= this.Lines[CurLine].Get_EndPos())
				EndLine = CurLine;
		}

		StartLine = Math.min(Math.max(0, StartLine), LinesCount - 1);
		EndLine   = Math.min(Math.max(0, EndLine), LinesCount - 1);

		StartPage = this.getPageByLine(StartLine);
		EndPage   = this.getPageByLine(EndLine);

		var DrawSelection  = new CParagraphDrawSelectionRange();
		DrawSelection.Draw = false;
		
		let drawSelectionState = new AscWord.ParagraphDrawSelectionState(this);
		for (let iLine = StartLine; iLine <= EndLine; ++iLine)
		{
			let paraLine = this.Lines[iLine];

			let iPage   = this.getPageByLine(iLine);
			let absPage = this.GetAbsolutePage(iPage);
			drawSelectionState.resetPage(iPage);
			drawSelectionState.resetLine(iLine);
			for (let iRange = 0, rangeCount = paraLine.Ranges.length; iRange < rangeCount; ++iRange)
			{
				let range = paraLine.Ranges[iRange];

				let rangeStart = range.StartPos;
				let rangeEnd   = range.EndPos;
				
				if (StartPos > rangeEnd || EndPos < rangeStart)
					continue;
				
				drawSelectionState.beginRange(iRange);
				for (var CurPos = rangeStart; CurPos <= rangeEnd; CurPos++)
				{
					var Item = this.Content[CurPos];
					Item.drawSelectionInRange(iLine, iRange, drawSelectionState);
				}
				drawSelectionState.endRange();
				
				if (!BeginRect)
				{
					let beginInfo = drawSelectionState.getBeginInfo();
					if (beginInfo)
					{
						BeginRect = {
							X    : beginInfo.x,
							Y    : beginInfo.y,
							W    : beginInfo.w,
							H    : beginInfo.h,
							Page : absPage
						}
					}
				}
				
				let endInfo = drawSelectionState.getEndInfo();
				if (endInfo)
				{
					EndRect = {
						X    : endInfo.x,
						Y    : endInfo.y,
						W    : endInfo.w,
						H    : endInfo.h,
						Page : absPage
					};
					
					_EndX = endInfo.x;
					_EndY = endInfo.y;
				}
			}
		}
	}
	else
	{
		var oPos = this.GetTargetPos();

		_StartX   = oPos.X;
		_StartY   = oPos.Y;
		_EndX     = oPos.X;
		_EndY     = oPos.Y + oPos.Height;
		StartPage = this.CurPos.PagesPos;
		EndPage   = this.CurPos.PagesPos;
	}

	if (null === BeginRect)
	{
		BeginRect = {
			X    : _StartX === null ? this.Pages[StartPage].X : _StartX,
			Y    : _StartY === null ? this.Pages[StartPage].Y : _StartY,
			W    : 0,
			H    : 0,
			Page : this.GetAbsolutePage(StartPage)
		};
	}

	if (null === EndRect)
	{
		EndRect = {
			X    : _EndX === null ? this.Pages[StartPage].X : _EndX,
			Y    : _EndY === null ? this.Pages[StartPage].Y : _EndY,
			W    : 0,
			H    : 0,
			Page : this.GetAbsolutePage(EndPage)
		};
	}
	
	return {
		Start     : BeginRect,
		End       : EndRect,
		Direction : this.GetSelectDirection()
	};
};
Paragraph.prototype.GetSelectDirection = function()
{
	if (true !== this.Selection.Use)
		return 0;

	if (this.Selection.StartPos < this.Selection.EndPos)
		return 1;
	else if (this.Selection.StartPos > this.Selection.EndPos)
		return -1;

	return this.Content[this.Selection.StartPos].GetSelectDirection();
};
Paragraph.prototype.GetSelectionAnchorPos = function()
{
	var X0 = this.X, X1 = this.XLimit, Y = this.Y, Page = this.GetAbsolutePage(0);
	if (true === this.ApplyToAll)
	{
		// Do nothing
	}
	else if (true === this.Selection.Use)
	{
		var StartPos = this.Selection.StartPos;
		var EndPos   = this.Selection.EndPos;

		if (StartPos > EndPos)
		{
			StartPos = this.Selection.EndPos;
			EndPos   = this.Selection.StartPos;
		}

		var LinesCount = this.Lines.length;
		var StartLine  = -1;
		var EndLine    = -1;

		for (var CurLine = 0; CurLine < LinesCount; CurLine++)
		{
			if (-1 === StartLine && StartPos >= this.Lines[CurLine].Get_StartPos() && StartPos <= this.Lines[CurLine].Get_EndPos())
				StartLine = CurLine;

			if (EndPos >= this.Lines[CurLine].Get_StartPos() && EndPos <= this.Lines[CurLine].Get_EndPos())
				EndLine = CurLine;
		}

		StartLine = Math.min(Math.max(0, StartLine), LinesCount - 1);
		EndLine   = Math.min(Math.max(0, EndLine), LinesCount - 1);

		let drawSelectionState = new AscWord.ParagraphDrawSelectionState(this);
		for (let iLine = StartLine; iLine <= EndLine; ++iLine)
		{
			let paraLine = this.Lines[iLine];
			
			let iPage = this.getPageByLine(iLine);
			drawSelectionState.resetPage(iPage);
			drawSelectionState.resetLine(iLine);
			
			var Result = null;
			for (let iRange = 0, rangeCount = paraLine.Ranges.length; iRange < rangeCount; ++iRange)
			{
				let range = paraLine.Ranges[iRange];

				var RStartPos = range.StartPos;
				var REndPos   = range.EndPos;

				// If the intersection with the selection is empty, then skip this segment
				if (StartPos > REndPos || EndPos < RStartPos)
					continue;

				drawSelectionState.beginRange(iRange);
				for (var CurPos = RStartPos; CurPos <= REndPos; CurPos++)
				{
					var Item = this.Content[CurPos];
					Item.drawSelectionInRange(iLine, iRange, drawSelectionState);
				}
				drawSelectionState.endRange();
				
				let selectionRanges = drawSelectionState.getSelectionRanges();
				for (let iSel = 0; iSel < selectionRanges.length; ++iSel)
				{
					let _x = selectionRanges[iSel].x;
					let _w = selectionRanges[iSel].w;
					let _y = selectionRanges[iSel].y;
					
					if (_w > 0.001)
					{
						X0 = _x;
						X1 = _x + _w;
						Y  = _y;
						
						Page = this.GetAbsolutePage(iPage);
						
						if (null === Result)
							Result = {X0 : X0, X1 : X1, Y : Y, Page : Page};
						else
						{
							Result.X0 = Math.min(Result.X0, X0);
							Result.X1 = Math.max(Result.X1, X1);
						}
					}
				}
			}

			if (null !== Result)
			{
				return Result;
			}
		}
	}
	else
	{
		// Current point
		X0   = this.CurPos.X;
		X1   = this.CurPos.X;
		Y    = this.CurPos.Y;
		Page = this.GetAbsolutePage(this.CurPos.PagesPos);
	}

	return {X0 : X0, X1 : X1, Y : Y, Page : Page};
};
/**
 * Return the selected text
 */
Paragraph.prototype.GetSelectedText = function(bClearText, oPr)
{
	var Str = "";

	if (!oPr || false !== oPr.Numbering)
	{
		var oNumPr = this.GetNumPr();
		if (oNumPr && oNumPr.IsValid() && this.IsSelectionFromStart(false))
			Str += this.GetNumberingTextWithSuffix(oPr);
	}

	var Count = this.Content.length;
	for (var Pos = 0; Pos < Count; Pos++)
	{
		var _Str = this.Content[Pos].GetSelectedText(true === this.ApplyToAll, bClearText, oPr);

		if (null === _Str)
			return null;

		Str += _Str;
	}

	return Str;
};
Paragraph.prototype.GetSelectedElementsInfo = function(oInfo, ContentPos, Depth)
{
	if (!oInfo)
		oInfo = new CSelectedElementsInfo();
		
	oInfo.SetParagraph(this);

	if (ContentPos)
	{
		var Pos = ContentPos.Get(Depth);
		if (this.Content[Pos].GetSelectedElementsInfo)
			this.Content[Pos].GetSelectedElementsInfo(oInfo, ContentPos, Depth + 1);
	}
	else
	{
		if (true === this.Selection.Use && (oInfo.IsCheckAllSelection() || this.Selection.StartPos === this.Selection.EndPos))
		{
			var nStartPos = this.Selection.StartPos < this.Selection.EndPos ? this.Selection.StartPos : this.Selection.EndPos;
			var nEndPos   = this.Selection.StartPos < this.Selection.EndPos ? this.Selection.EndPos : this.Selection.StartPos;

			for (var nPos = nStartPos; nPos <= nEndPos; ++nPos)
			{
				this.Content[nPos].GetSelectedElementsInfo(oInfo);
			}
		}
		else if (false === this.Selection.Use)
		{
			this.Content[this.CurPos.ContentPos].GetSelectedElementsInfo(oInfo);
		}

		if (true !== this.Selection.Use)
		{
			var oNextElement = this.GetNextRunElement();
			var oPrevElement = this.GetPrevRunElement();

			if (oNextElement)
			{
				if (para_PageNum === oNextElement.Type)
				{
					oInfo.SetPageNum(oNextElement);
				}
				else if (para_PageCount === oNextElement.Type)
				{
					oInfo.SetPagesCount(oNextElement);
				}
			}

			if (oPrevElement)
			{
				if (para_PageNum === oPrevElement.Type)
				{
					oInfo.SetPageNum(oPrevElement);
				}
				else if (para_PageCount === oPrevElement.Type)
				{
					oInfo.SetPagesCount(oPrevElement);
				}
			}
		}
	}

	var arrComplexFields = this.GetComplexFieldsByPos(ContentPos ? ContentPos : (this.Selection.Use === true ? this.Get_ParaContentPos(false, false) : this.Get_ParaContentPos(false)), false);
	if (arrComplexFields.length > 0)
		oInfo.SetComplexFields(arrComplexFields);
	
	return oInfo;
};
Paragraph.prototype.GetElementsInfoByXY = function(oInfo, X, Y, CurPage)
{
	let searchPosXY = this.getSearchPosByXY(X, Y, CurPage, false, false);
	this.GetSelectedElementsInfo(oInfo, searchPosXY.getPos(), 0);
};
Paragraph.prototype.GetSelectedContent = function(oSelectedContent)
{
	if (true !== this.Selection.Use)
		return;

	var isAllSelected = (true === this.IsSelectionFromStart(true) && true === this.Selection_CheckParaEnd());

	var nStartPos = this.Selection.StartPos;
	var nEndPos   = this.Selection.EndPos;
	if (nStartPos > nEndPos)
	{
		nStartPos = this.Selection.EndPos;
		nEndPos   = this.Selection.StartPos;
	}

	var oPara = null;
	if (oSelectedContent.IsTrackRevisions())
	{
		oPara = new AscWord.Paragraph(this.Parent, !this.bFromDocument);
		oPara.Set_Pr(this.Pr.Copy());
		oPara.TextPr.Set_Value(this.TextPr.Value.Copy());

		for (var nPos = nStartPos, nParaPos = 0; nPos <= nEndPos; ++nPos)
		{
			var oNewItem = this.Content[nPos].GetSelectedContent(oSelectedContent);
			if (oNewItem)
			{
				if (oNewItem.Type === para_RevisionMove)
				{
					oSelectedContent.SetMovedParts(true);
				}
				else
				{
					oPara.AddToContent(nParaPos, oNewItem);
					nParaPos++;
				}
			}
		}
	}
	else
	{
		if (isAllSelected)
		{
			oPara = this.Copy(this.Parent);
		}
		else
		{
			oPara = new AscWord.Paragraph(this.Parent, !this.bFromDocument);

			// Copy the settings
			oPara.Set_Pr(this.Pr.Copy(true));
			oPara.TextPr.Set_Value(this.TextPr.Value.Copy());

			// Copy the paragraph content
			for (var Pos = nStartPos, nParaPos = 0; Pos <= nEndPos; Pos++)
			{
				var Item = this.Content[Pos];

				if ((nStartPos === Pos || nEndPos === Pos) && true !== Item.IsSelectedAll())
				{
					var Content = Item.CopyContent(true);
					for (var ContentPos = 0, ContentLen = Content.length; ContentPos < ContentLen; ContentPos++)
					{
						if (Content[ContentPos].Type !== para_RevisionMove)
						{
							oPara.Internal_Content_Add(nParaPos, Content[ContentPos], false);
							nParaPos++;
						}
					}
				}
				else
				{
					if (Item.Type !== para_RevisionMove)
					{
						oPara.Internal_Content_Add(nParaPos, Item.Copy(false, {CopyReviewPr : true}), false);
						nParaPos++;
					}
				}
			}

			// Add a section at the end
			if (undefined !== this.SectPr)
			{
				var SectPr = new AscWord.SectPr(this.SectPr.LogicDocument);
				SectPr.Copy(this.SectPr);
				oPara.Set_SectionPr(SectPr);
			}
		}
	}

	if (oPara)
	{
		if (oSelectedContent.IsSaveNumberingValues() && this.GetParent())
		{
			var oParent    = this.GetParent();
			var oNumPr     = this.GetNumPr();
			var oPrevNumPr = this.GetPrChangeNumPr();

			var oNumInfo     = oNumPr ? oParent.CalculateNumberingValues(this, oNumPr, true) : null;
			var oPrevNumInfo = oPrevNumPr ? oParent.CalculateNumberingValues(this. oPrevNumPr, true) : null;

			oPara.SaveNumberingValues(oNumInfo, oPrevNumInfo);
		}

		oSelectedContent.Add(new AscCommonWord.CSelectedElement(oPara, isAllSelected));
	}
};
Paragraph.prototype.CheckHitInParaEnd = function(X, Y, CurPage)
{
	var oContentPos = this.getSearchPosByXY(X, Y, CurPage, false, true).getInTextPos();
	return (oContentPos.Get(0) === (this.Content.length - 1));
};
Paragraph.prototype.GetRunElementByXY = function(x, y, curPage)
{
	let searchPos = this.getSearchPosByXY(x, y, curPage, false, true);
	if (!searchPos.isInText())
		return null;
	
	let contentPos = searchPos.getInTextPos();
	return this.Get_RunElementByPos(contentPos);
};
/**
 * Set the saved numbering value for this paragraph (used when printing the selected fragment)
 * @param arrNumInfo
 * @param arrPrevNumInfo
 */
Paragraph.prototype.SaveNumberingValues = function(arrNumInfo, arrPrevNumInfo)
{
	this.SavedNumberingValues = {
		NumInfo     : arrNumInfo,
		PrevNumInfo : arrPrevNumInfo
	};
};
/**
 * Get the saved numbering value for the given paragraph (used when printing the selected fragment)
 * @returns {{NumInfo: *, PrevNumInfo: *}|*}
 */
Paragraph.prototype.GetSavedNumberingValues = function()
{
	return this.SavedNumberingValues;
};
Paragraph.prototype.GetCalculatedTextPr = function()
{
	var TextPr;
	if (true === this.ApplyToAll)
	{
		var oState = this.SaveSelectionState();
		this.SelectAll(1);

		var StartPos = 0;
		var Count    = this.Content.length;
		while (true !== this.Content[StartPos].IsCursorPlaceable() && StartPos < Count - 1)
			StartPos++;

		TextPr    = this.Content[StartPos].Get_CompiledTextPr(true);
		var Count = this.Content.length;

		for (var CurPos = StartPos + 1; CurPos < Count; CurPos++)
		{
			var TempTextPr = this.Content[CurPos].Get_CompiledTextPr(false);
			if (null !== TempTextPr && undefined !== TempTextPr && true !== this.Content[CurPos].IsSelectionEmpty())
				TextPr = TextPr.Compare(TempTextPr);
		}

		this.LoadSelectionState(oState);
	}
	else
	{
		if (true === this.Selection.Use)
		{
			var StartPos = this.Selection.StartPos;
			var EndPos   = this.Selection.EndPos;

			if (StartPos > EndPos)
			{
				StartPos = this.Selection.EndPos;
				EndPos   = this.Selection.StartPos;
			}

			// TODO: Rework this as soon as we get rid of para_End.

			if (StartPos === EndPos && this.Content.length - 1 === EndPos)
			{
				TextPr = this.Get_CompiledPr2(false).TextPr.Copy();
				TextPr.Merge(this.TextPr.Value);
			}
			else
			{
				var bCheckParaEnd = false;
				if (this.Content.length - 1 === EndPos && true !== this.Content[EndPos].IsSelectionEmpty(true))
				{
					EndPos--;
					bCheckParaEnd = true;
				}

				// First skip all empty elements. After this operation we may end up in an element in which
				// the cursor cannot be, so we search backward for the first suitable element.
				var OldStartPos = StartPos;
				while (true === this.Content[StartPos].IsSelectionEmpty() && StartPos < EndPos)
					StartPos++;

				while (true !== this.Content[StartPos].IsCursorPlaceable() && StartPos > OldStartPos)
					StartPos--;


				if (bCheckParaEnd && StartPos === EndPos && this.Content[StartPos].IsSelectionEmpty())
					TextPr = null;
				else
					TextPr = this.Content[StartPos].Get_CompiledTextPr(true);

				// If it so happens that we are in an element without settings, then we take the settings for
				// the paragraph end character.
				if (null === TextPr)
				{
					TextPr = this.Get_CompiledPr2(false).TextPr.Copy();
					TextPr.Merge(this.TextPr.Value);
					TextPr.CheckFontScale();
				}

				for (var CurPos = StartPos + 1; CurPos <= EndPos; CurPos++)
				{
					var TempTextPr = this.Content[CurPos].Get_CompiledTextPr(false);

					if (null === TextPr || undefined === TextPr)
						TextPr = TempTextPr;
					else if (null !== TempTextPr && undefined !== TempTextPr && true !== this.Content[CurPos].IsSelectionEmpty())
						TextPr = TextPr.Compare(TempTextPr);
				}

				if (true === bCheckParaEnd)
				{
					var EndTextPr = this.Get_CompiledPr2(false).TextPr.Copy();
					EndTextPr.Merge(this.TextPr.Value);
					EndTextPr.CheckFontScale();
					TextPr = TextPr.Compare(EndTextPr);
				}
			}
		}
		else
		{
			TextPr = this.Content[this.CurPos.ContentPos].Get_CompiledTextPr(true);

			var oRun = this.Get_ElementByPos(this.Get_ParaContentPos(false, false, false));
			if (para_Run === oRun.Type && oRun.IsCurPosNearFootEndnoteReference())
				TextPr.VertAlign = AscCommon.vertalign_Baseline;
		}
	}

	if (!TextPr)
		TextPr = this.TextPr.GetCompiledPr();

	// TODO: For now we always return the font from Ascii, this will need to be reworked in the future
	if (undefined !== TextPr.RFonts && null !== TextPr.RFonts)
	{
		TextPr.ReplaceThemeFonts(this.GetTheme().themeElements.fontScheme);

		if (!TextPr.FontFamily)
			TextPr.FontFamily = {Name : "", Index : -1};

		TextPr.FontFamily.Name  = TextPr.RFonts.Ascii.Name;
		TextPr.FontFamily.Index = TextPr.RFonts.Ascii.Index;
	}

	return TextPr;
};
Paragraph.prototype.GetCalculatedParaPr = function()
{
	var ParaPr = this.Get_CompiledPr2(false).ParaPr;
	ParaPr.Locked = this.Lock.Is_Locked();

	if (!ParaPr.PStyle && this.bFromDocument && this.LogicDocument && this.LogicDocument.GetStyles)
		ParaPr.PStyle = this.LogicDocument.GetStyles().GetDefaultParagraph();

	if (undefined !== ParaPr.OutlineLvl && undefined === this.Pr.OutlineLvl)
		ParaPr.OutlineLvlStyle = true;

	// Contrary to the specification, if the frame has the H parameter set and HRule not set, we must treat it as AtLeast, not Auto
	if (ParaPr.FramePr && undefined !== ParaPr.FramePr.H && undefined === ParaPr.FramePr.HRule)
		ParaPr.FramePr.HRule = Asc.linerule_AtLeast;

	return ParaPr;
};
/**
 * Check whether the paragraph is empty
 */
Paragraph.prototype.Is_Empty = function(Props)
{
	let Pr = Props ? Props : {};
	Pr.SkipEnd = true;

	if (undefined !== Props)
	{
		if (undefined !== Props.SkipNewLine)
			Pr.SkipNewLine = true;

		if (Props.SkipComplexFields)
			Pr.SkipComplexFields = true;

		if (undefined !== Props.SkipPlcHldr)
			Pr.SkipPlcHldr = Props.SkipPlcHldr;
	}

	var ContentLen = this.Content.length;
	for (var CurPos = 0; CurPos < ContentLen; CurPos++)
	{
		if (false === this.Content[CurPos].Is_Empty(Pr))
			return false;
	}

	return true;
};
/**
 * Check whether we hit the text
 */
Paragraph.prototype.IsInText = function(X, Y, CurPage)
{
	if (CurPage < 0 || CurPage >= this.Pages.length)
		return null;

	let searchPosXY = this.getSearchPosByXY(X, Y, CurPage, false, true);
	if (true === searchPosXY.isInText())
		return this;

	return null;
};
/**
 * Is paragraph inside SmartArt
 * @param bReturnShape {boolean}
 * @returns {boolean|null|AscFormat.CShape}
 */
Paragraph.prototype.IsInsideSmartArtShape = function (bReturnShape)
{
	const oShape = this.Parent && this.Parent.Is_DrawingShape(true);
	if (oShape)
	{
		if (oShape.isObjectInSmartArt && oShape.isObjectInSmartArt())
		{
			if (bReturnShape)
			{
				return oShape;
			}
			return !!oShape;
		}
	}
	return bReturnShape ? null : false;
};
Paragraph.prototype.IsUseInDocument = function(Id)
{
	if (undefined !== Id && null !== Id)
	{
		let isFound = false;
		for (let nIndex = 0, nCount = this.Content.length; nIndex < nCount; ++nIndex)
		{
			if (this.Content[nIndex].Get_Id() === Id)
			{
				isFound = true;
				break;
			}
		}

		if (!isFound)
			return false;
	}

	if (-1 === this.GetIndex())
		return false;

	return this.Parent.IsUseInDocument();
};
Paragraph.prototype.SelectThisElement = function(nDirection, isUseInnerSelection)
{
	let oStartPos, oEndPos;
	if (isUseInnerSelection)
	{
		oStartPos = this.Get_ParaContentPos(true, true, false);
		oEndPos   = this.Get_ParaContentPos(true, false, false);
	}
	else
	{
		oStartPos = this.GetStartPos();
		oEndPos   = this.GetEndPos(true);
	}

	if (nDirection < 0)
	{
		let oTemp = oStartPos;
		oStartPos = oEndPos;
		oEndPos   = oTemp;
	}

	this.Selection.Use   = true;
	this.Selection.Start = false;
	this.Set_ParaContentPos(oStartPos, true, -1, -1);
	this.Set_SelectionContentPos(oStartPos, oEndPos, false);
	this.Document_SetThisElementCurrent(false);
	return true;
};
Paragraph.prototype.SetThisElementCurrent = function()
{
	this.Set_ParaContentPos(this.GetStartPos(), true, -1, -1, false);
	this.Document_SetThisElementCurrent(false);
};
Paragraph.prototype.SetCurrentPos = function(nPos)
{
	this.CurPos.ContentPos = Math.max(0, Math.min(this.Content.length - 1, nPos));
};
/**
 * Check whether the selection is empty
 */
Paragraph.prototype.IsSelectionEmpty = function(bCheckHidden)
{
	if (undefined === bCheckHidden)
		bCheckHidden = true;

	if (true === this.Selection.Use)
	{
		var StartPos = this.Selection.StartPos;
		var EndPos   = this.Selection.EndPos;

		if (StartPos > EndPos)
		{
			EndPos   = this.Selection.StartPos;
			StartPos = this.Selection.EndPos;
		}

		for (var CurPos = StartPos; CurPos <= EndPos; CurPos++)
		{
			if (true !== this.Content[CurPos].IsSelectionEmpty(bCheckHidden))
				return false;
		}
	}

	return true;
};
Paragraph.prototype.Get_StartTabsCount = function(TabsCounter)
{
	var ContentLen = this.Content.length;
	for (var Pos = 0; Pos < ContentLen; Pos++)
	{
		var Element = this.Content[Pos];
		if (false === Element.Get_StartTabsCount(TabsCounter))
			return false;
	}

	return true;
};
Paragraph.prototype.Remove_StartTabs = function(TabsCounter)
{
	var ContentLen = this.Content.length;
	for (var Pos = 0; Pos < ContentLen; Pos++)
	{
		var Element = this.Content[Pos];
		if (false === Element.Remove_StartTabs(TabsCounter))
			return false;
	}

	return true;
};
/**
 * Apply the given numbering to this paragraph (taking into account indents, the number of tabs at the start of the paragraph, etc.)
 * @param sNumId {string}
 * @param nLvl {number} 0..8
 * @param checkIndents {boolean} - Whether to choose the level by indents
 */
Paragraph.prototype.ApplyNumPr = function(sNumId, nLvl, checkIndents)
{
	var ParaPr    = this.Get_CompiledPr2(false).ParaPr;
	var NumPr_old = this.GetNumPr();

	var SelectionUse       = this.IsSelectionUse();
	var SelectedOneElement = this.Parent.IsSelectedSingleElement();

	// When more than 1 paragraph is selected, numbering is not added to empty paragraphs without numbering
	if (true === SelectionUse && true !== SelectedOneElement && true === this.Is_Empty() && !this.GetNumPr())
		return;

	this.RemoveNumPr();

	// Calculate the number of tabs at the start of the paragraph
	var TabsCounter = new CParagraphTabsCounter();
	this.Get_StartTabsCount(TabsCounter);

	var TabsCount = TabsCounter.Count;
	var TabsPos   = TabsCounter.Pos;

	// Calculate the left border and the first line shift, taking the leading tabs into account
	var X = ParaPr.Ind.Left + ParaPr.Ind.FirstLine;
	if (TabsCount > 0 && ParaPr.Ind.FirstLine < 0)
	{
		X = ParaPr.Ind.Left;
		TabsCount--;
	}

	var ParaTabsCount = ParaPr.Tabs.Get_Count();
	while (TabsCount)
	{
		// Look for the nearest tab

		var TabFound = false;
		for (var TabIndex = 0; TabIndex < ParaTabsCount; TabIndex++)
		{
			var Tab = ParaPr.Tabs.Get(TabIndex);

			if (Tab.Pos > X)
			{
				X        = Tab.Pos;
				TabFound = true;
				break;
			}
		}

		// Look by the default shift
		if (false === TabFound)
		{
			var NewX = 0;
			while (X >= NewX)
				NewX += AscCommonWord.Default_Tab_Stop;

			X = NewX;
		}

		TabsCount--;
	}

	var oNumbering = this.Parent.GetNumbering();
	var oNum       = oNumbering.GetNum(sNumId);

	this.private_AddPrChange();

	// If the paragraph had no numbering originally
	if (undefined === NumPr_old)
	{
		if ((true === SelectedOneElement || false === SelectionUse) && undefined !== nLvl && null !== nLvl)
		{
			// First check the previous element, if it has exactly the same numbering, then copy its shifts
			var Prev          = this.Get_DocumentPrev();
			var PrevNumbering = ( null != Prev ? (type_Paragraph === Prev.GetType() ? Prev.GetNumPr() : undefined) : undefined );
			if (undefined != PrevNumbering && sNumId === PrevNumbering.NumId && nLvl === PrevNumbering.Lvl)
			{
				var NewFirstLine = Prev.Pr.Ind.FirstLine;
				var NewLeft      = Prev.Pr.Ind.Left;
				AscCommon.History.Add(new CChangesParagraphIndFirst(this, this.Pr.Ind.FirstLine, NewFirstLine));
				AscCommon.History.Add(new CChangesParagraphIndLeft(this, this.Pr.Ind.Left, NewLeft));

				// When adding a list to a paragraph, delete all its own shifts
				this.Pr.Ind.FirstLine = NewFirstLine;
				this.Pr.Ind.Left      = NewLeft;
			}
			else
			{
				// Set the given numbering and shifts. The shift is made to the nearest standard tab stop

				var oNumParaPr = oNum.GetLvl(nLvl).GetParaPr();
				if (undefined != oNumParaPr.Ind && undefined != oNumParaPr.Ind.Left)
				{
					oNum.ShiftLeftInd(X + 12.5);
					//oNum.ShiftLeftInd(X + oNumParaPr.Ind.Left);

					AscCommon.History.Add(new CChangesParagraphIndFirst(this, this.Pr.Ind.FirstLine, undefined));
					AscCommon.History.Add(new CChangesParagraphIndLeft(this, this.Pr.Ind.Left, undefined));

					// When adding a list to a paragraph, delete all its own shifts
					this.Pr.Ind.FirstLine = undefined;
					this.Pr.Ind.Left      = undefined;
				}
			}

			this.Pr.NumPr = new AscWord.NumPr(sNumId, nLvl);
			AscCommon.History.Add(new CChangesParagraphNumbering(this, NumPr_old, this.Pr.NumPr));
			this.private_RefreshNumbering(NumPr_old);
			this.private_RefreshNumbering(this.Pr.NumPr);
		}
		else
		{
			// If several paragraphs are selected, then determine the level of this numbering by the X shift

			var LvlFound  = -1;
			if (false !== checkIndents)
			{
				for (var LvlIndex = 0; LvlIndex < 9; ++LvlIndex)
				{
					var oNumLvl = oNum.GetLvl(LvlIndex);
					if (oNumLvl)
					{
						var oNumParaPr = oNumLvl.GetParaPr();
						
						if (undefined != oNumParaPr.Ind && undefined != oNumParaPr.Ind.Left && X <= oNumParaPr.Ind.Left)
						{
							LvlFound = LvlIndex;
							break;
						}
					}
				}
				if (-1 === LvlFound)
					LvlFound = 0;
			}
			else
			{
				LvlFound = undefined !== nLvl ? nLvl : 0;
			}
			
			if (this.Pr.Ind && (undefined !== this.Pr.Ind || undefined !== this.Pr.Ind.Left))
			{
				AscCommon.History.Add(new CChangesParagraphIndFirst(this, this.Pr.Ind.FirstLine, undefined));
				AscCommon.History.Add(new CChangesParagraphIndLeft(this, this.Pr.Ind.Left, undefined));

				// When adding a list to a paragraph, delete all its own shifts
				this.Pr.Ind.FirstLine = undefined;
				this.Pr.Ind.Left      = undefined;
			}

			this.Pr.NumPr = new AscWord.NumPr(sNumId, LvlFound);
			AscCommon.History.Add(new CChangesParagraphNumbering(this, NumPr_old, this.Pr.NumPr));
			this.private_RefreshNumbering(NumPr_old);
			this.private_RefreshNumbering(this.Pr.NumPr);
		}

		// Delete all tabs at the start of the paragraph
		TabsCounter.Count = TabsCount;
		this.Remove_StartTabs(TabsCounter);
	}
	else
	{
		if (undefined === nLvl || null === nLvl)
			nLvl = NumPr_old.Lvl;
		
		// simply change the list so that it does not move
		this.Pr.NumPr = new AscWord.NumPr(sNumId, nLvl);

		AscCommon.History.Add(new CChangesParagraphNumbering(this, NumPr_old, this.Pr.NumPr));
		this.private_RefreshNumbering(NumPr_old);
		this.private_RefreshNumbering(this.Pr.NumPr);

		var Left      = ( NumPr_old.Lvl === nLvl ? undefined : ParaPr.Ind.Left );
		var FirstLine = ( NumPr_old.Lvl === nLvl ? undefined : ParaPr.Ind.FirstLine );

		AscCommon.History.Add(new CChangesParagraphIndFirst(this, this.Pr.Ind.FirstLine, FirstLine));
		AscCommon.History.Add(new CChangesParagraphIndLeft(this, this.Pr.Ind.Left, Left));

		this.Pr.Ind.FirstLine = FirstLine;
		this.Pr.Ind.Left      = Left;
	}

	// If the paragraph has a style set, then do not change it, if not, then set the standard
	// style for a paragraph with numbering.
	if (undefined === this.Style_Get())
	{
		if (this.bFromDocument)
			this.Style_Add(this.Parent.Get_Styles().Get_Default_ParaList());
	}

	// Need to recalculate the final style
	this.CompiledPr.NeedRecalc = true;
	this.private_UpdateTrackRevisionOnChangeParaPr(true);
	this.UpdateDocumentOutline();
};
/**
 * Add numbering to this paragraph without doing any additional actions
 * @param sNumId {?string} If undefined or null, then remove the numbering
 * @param nLvl {number} 0..8
 */
Paragraph.prototype.SetNumPr = function(sNumId, nLvl)
{
	if (undefined === sNumId || null === sNumId)
	{
		if (undefined !== this.Pr.NumPr)
		{
			this.private_AddPrChange();

			AscCommon.History.Add(new CChangesParagraphNumbering(this, this.Pr.NumPr, undefined));
			this.private_RefreshNumbering(this.Pr.NumPr);

			this.Pr.NumPr = undefined;

			this.CompiledPr.NeedRecalc = true;
			this.private_UpdateTrackRevisionOnChangeParaPr(true);
			this.UpdateDocumentOutline();
		}
	}
	else
	{
		if (nLvl < 0 || nLvl > 8)
			nLvl = 0;

		var oNumPrOld = this.Pr.NumPr;
		if (oNumPrOld && oNumPrOld.NumId === sNumId && oNumPrOld.Lvl === nLvl)
			return;

		this.private_AddPrChange();

		var oNewNumPr = new AscWord.NumPr(sNumId, nLvl);

		AscCommon.History.Add(new CChangesParagraphNumbering(this, this.Pr.NumPr, oNewNumPr));
		this.private_RefreshNumbering(oNewNumPr);
		this.private_RefreshNumbering(this.Pr.NumPr);

		this.Pr.NumPr = oNewNumPr;

		this.CompiledPr.NeedRecalc = true;
		this.private_UpdateTrackRevisionOnChangeParaPr(true);
		this.UpdateDocumentOutline();
	}
};
/**
 * Change the numbering level
 * @param isIncrease {boolean}
 */
Paragraph.prototype.IndDecNumberingLevel = function(isIncrease)
{
	let numPr = this.GetNumPr();
	if (!numPr)
		return;
	
	let oldLvl = numPr.Lvl;
	let newLvl = isIncrease ? Math.min(8, oldLvl + 1) : Math.max(0, oldLvl - 1);
	if (newLvl === oldLvl)
		return;
	
	this.private_AddPrChange();
	
	let change = new CChangesParagraphNumbering(this, this.Pr.NumPr, new AscWord.NumPr(numPr.NumId, newLvl));
	AscCommon.History.Add(change);
	change.Redo();
	
	this.private_UpdateTrackRevisionOnChangeParaPr(true);
	
	let logicDocument = this.GetLogicDocument();
	if (!logicDocument || !logicDocument.IsDocumentEditor())
		return;
	
	let num = logicDocument.GetNumbering().GetNum(numPr.NumId);
	if (!num)
		return;
	
	let pStyle = num.GetLvl(newLvl).GetPStyle();
	if (pStyle)
		this.Style_Add(pStyle);
	
	this.Set_Ind({Left : undefined, Right : this.Pr.Ind.Right, FirstLine : undefined}, true);
};
/**
 * Get the numbering setting of this paragraph, if there is one
 * @returns {?AscWord.NumPr}
 */
Paragraph.prototype.GetNumPr = function()
{
	var oNumPr = this.Get_CompiledPr2(false).ParaPr.NumPr;
	if (oNumPr && oNumPr.IsValid())
		return oNumPr.Copy();

	return undefined;
};
/**
 * Remove the numbering, taking into account that it may be set in the style
 */
Paragraph.prototype.RemoveNumPr = function()
{
	// If numbering was set in the style, then to cancel it (without deleting the numbering in the style)
	// we set NumPr with NumId undefined
	var OldNumPr = this.GetNumPr();
	var NewNumPr = undefined;
	if (undefined != this.CompiledPr.Pr.ParaPr.StyleNumPr)
	{
		NewNumPr = new AscWord.NumPr(0, 0);
	}

	this.private_AddPrChange();

	var OldNumPr = undefined != this.Pr.NumPr ? this.Pr.NumPr : undefined;

	AscCommon.History.Add(new CChangesParagraphNumbering(this, OldNumPr, NewNumPr));
	this.private_RefreshNumbering(OldNumPr);
	this.private_RefreshNumbering(NewNumPr);

	this.Pr.NumPr = NewNumPr;

	if (undefined != this.Pr.Ind && undefined != OldNumPr)
	{
		// When removing numbering from a paragraph, if the first line indent is > 0, then
		// increase the left indent of the paragraph and make the first line 0, and if the indent of
		// the first line is < 0, then just make the first line indent 0.

		if (undefined === this.Pr.Ind.FirstLine || Math.abs(this.Pr.Ind.FirstLine) < 0.001)
		{
			if (undefined != OldNumPr && undefined != OldNumPr.NumId && this.Parent)
			{
				var oNum = this.Parent.GetNumbering().GetNum(OldNumPr.NumId);
				if (oNum)
				{
					var oLvl = oNum.GetLvl(OldNumPr.Lvl);
					var oLvlParaPr = oLvl ? oLvl.GetParaPr() : null;
					if (oLvlParaPr && undefined != oLvlParaPr.Ind && undefined != oLvlParaPr.Ind.Left)
					{
						var CurParaPr         = this.Get_CompiledPr2(false).ParaPr;
						var Left              = CurParaPr.Ind.Left + CurParaPr.Ind.FirstLine;
						var NumLeftCorrection = ( undefined != oLvlParaPr.Ind.FirstLine ? Math.abs(oLvlParaPr.Ind.FirstLine) : 0 );

						var NewFirstLine = 0;
						var NewLeft      = Left < 0 ? Left : Math.max(0, Left - NumLeftCorrection);

						AscCommon.History.Add(new CChangesParagraphIndLeft(this, this.Pr.Ind.Left, NewLeft));
						AscCommon.History.Add(new CChangesParagraphIndFirst(this, this.Pr.Ind.FirstLine, NewFirstLine));
						this.Pr.Ind.Left      = NewLeft;
						this.Pr.Ind.FirstLine = NewFirstLine;
					}
				}
			}
		}
		else if (this.Pr.Ind.FirstLine < 0)
		{
			AscCommon.History.Add(new CChangesParagraphIndFirst(this, this.Pr.Ind.FirstLine, 0));
			this.Pr.Ind.FirstLine = 0;
		}
		else if (undefined != this.Pr.Ind.Left && this.Pr.Ind.FirstLine > 0)
		{
			AscCommon.History.Add(new CChangesParagraphIndLeft(this, this.Pr.Ind.Left, this.Pr.Ind.Left + this.Pr.Ind.FirstLine));
			AscCommon.History.Add(new CChangesParagraphIndFirst(this, this.Pr.Ind.FirstLine, 0));
			this.Pr.Ind.Left += this.Pr.Ind.FirstLine;
			this.Pr.Ind.FirstLine = 0;
		}
	}

	// On removal, check the style. If this style is the default style
	// for paragraphs with numbering, then also remove the style entry.
	var StyleId    = this.Style_Get();
	var NumStyleId = this.LogicDocument ? this.LogicDocument.Get_Styles().Get_Default_ParaList() : null;
	if (StyleId === NumStyleId)
		this.Style_Remove();

	// Need to recalculate the final style
	this.CompiledPr.NeedRecalc = true;
	this.private_UpdateTrackRevisionOnChangeParaPr(true);
	this.UpdateDocumentOutline();
};
/**
 * Check whether this paragraph has numbering
 * @returns {boolean}
 */
Paragraph.prototype.HaveNumbering = function()
{
	return (!!this.GetNumPr());
};
/**
 * Get the compiled text settings for the numbering character
 * @returns {?CTextPr}
 */
Paragraph.prototype.GetNumberingCompiledPr = function()
{
	var oNumPr = this.GetNumPr();
	if (!oNumPr || !this.LogicDocument)
		return null;

	var oNumbering = this.LogicDocument.GetNumbering();
	var oNumLvl    = oNumbering.GetNum(oNumPr.NumId).GetLvl(oNumPr.Lvl);

	var oTextPr = this.Get_CompiledPr2(false).TextPr.Copy();
	oTextPr.Merge(this.TextPr.Value);
	oTextPr.Merge(oNumLvl.GetTextPr());
	return oTextPr;
};
//----------------------------------------------------------------------------------------------------------------------
// Functions for working with paragraph numbering in presentations
//----------------------------------------------------------------------------------------------------------------------
Paragraph.prototype.Add_PresentationNumbering = function(Bullet)
{
	var ParaPr                 = this.Get_CompiledPr2(false).ParaPr;
	var _OldBullet = this.Pr.Bullet;
	this.CompiledPr.NeedRecalc = true;

	var _Bullet;
	if(!ParaPr.Bullet)
	{
		_Bullet = Bullet;
	}
	else
	{
		_Bullet = ParaPr.Bullet.createDuplicate();
		_Bullet.merge(Bullet);
	}
	var oBullet2;
	if (_Bullet)
	{
		oBullet2 = _Bullet;
		this.Pr.Bullet             = undefined;
		var oTheme = this.Get_Theme();
		var oColorMap = this.Get_ColorMap();
		var oUndefParaPr = this.Get_CompiledPr2(false).ParaPr;
		var NewType      = oBullet2.getBulletType();
		var UndefType    = oUndefParaPr.Bullet ? oUndefParaPr.Bullet.getBulletType(oTheme, oColorMap) : AscFormat.numbering_presentationnumfrmt_None;
		var LeftInd;

		if (NewType === UndefType)
		{
			if (NewType === AscFormat.numbering_presentationnumfrmt_Char || NewType === AscFormat.numbering_presentationnumfrmt_Blip)// bullets
			{
				var oUndefPresentationBullet = oUndefParaPr.Bullet.getPresentationBullet(oTheme, oColorMap);
				var oNewPresentationBullet   = oBullet2.getPresentationBullet(oTheme, oColorMap);
				if (oUndefPresentationBullet.m_sChar && oUndefPresentationBullet.m_sChar === oNewPresentationBullet.m_sChar ||
					oUndefPresentationBullet.m_sSrc && oUndefPresentationBullet.m_sSrc === oNewPresentationBullet.m_sSrc)// the characters or image ids matched. nothing needs to be set.
				{
					this.Pr.Bullet = _OldBullet;
					this.Set_Bullet(undefined);
				}
				else
				{
					this.Pr.Bullet = _OldBullet;
					if(_OldBullet)
					{
						if(_OldBullet.bulletSize && !oBullet2.bulletSize)
						{
							oBullet2.bulletSize = _OldBullet.bulletSize.createDuplicate();
						}
						if(_OldBullet.bulletColor && !oBullet2.bulletColor)
						{
							oBullet2.bulletColor = _OldBullet.bulletColor.createDuplicate();
						}
					}
					this.Set_Bullet(oBullet2.createDuplicate());// the type matched, but the characters did not. set Bullet.
																// Indent is not set in this case, as it is done by
																// PowerPoint.
				}
			}
			else // numbering or absence of numbering
			{
				this.Pr.Bullet = _OldBullet;
				this.Set_Bullet(undefined);
			}
			this.Set_Ind({Left : undefined, FirstLine : undefined}, true);
		}
		else// the type did not match. set the bullet, and also check whether Indent needs to be set.
		{
			this.Pr.Bullet = _OldBullet;
			this.CompiledPr.NeedRecalc = true;
			if(_OldBullet )
			{
				if(_OldBullet.bulletSize && !oBullet2.bulletSize)
				{
					oBullet2.bulletSize = _OldBullet.bulletSize.createDuplicate();
				}
				if(_OldBullet.bulletColor && !oBullet2.bulletColor)
				{
					oBullet2.bulletColor = _OldBullet.bulletColor.createDuplicate();
				}
				if(_OldBullet.bulletType && AscFormat.isRealNumber(_OldBullet.bulletType.startAt)
					&& (oBullet2.bulletType && !AscFormat.isRealNumber(oBullet2.bulletType.startAt)))
				{
					oBullet2.bulletType.startAt = _OldBullet.bulletType.startAt;
				}
			}
			if(!oBullet2.isEqual(this.Pr.Bullet))
			{
				if (NewType === AscFormat.numbering_presentationnumfrmt_Blip && !oBullet2.getImageBulletURL())
				{
					var oldUrl = this.Pr.Bullet && this.Pr.Bullet.getImageBulletURL()
					if (oldUrl)
					{
						oBullet2.setImageBulletURL(oldUrl);
					} else
					{
						return;
					}
				}
				var bEqualBulletType = false;
				if(oBullet2.bulletType && this.Pr.Bullet && this.Pr.Bullet.bulletType)
				{
					bEqualBulletType = this.Pr.Bullet.bulletType.IsIdentical(oBullet2.bulletType);
				}
				this.Set_Bullet(oBullet2.createDuplicate());
				if(!bEqualBulletType)
				{
					LeftInd = Math.min(ParaPr.Ind.Left, ParaPr.Ind.Left + ParaPr.Ind.FirstLine);
					var oFirstRunPr = this.Get_FirstTextPr2();

					var Indent = oFirstRunPr.FontSize*0.305954545 + 2.378363636;
					if (NewType === AscFormat.numbering_presentationnumfrmt_Char || NewType === AscFormat.numbering_presentationnumfrmt_Blip)
					{
						this.Set_Ind({Left : LeftInd + Indent, FirstLine : -Indent}, false);
					}
					else if (NewType === AscFormat.numbering_presentationnumfrmt_None)
					{
						this.Set_Ind({FirstLine : 0, Left : LeftInd}, false);
					}
					else
					{
						if (!IsPrNumberingSameType(NewType, UndefType))
						{
							if (!IsRomanPrNumbering(NewType))
							{
								this.Set_Ind({Left : LeftInd + Indent, FirstLine : -Indent}, false);
							}
							else
							{
								this.Set_Ind({Left : LeftInd + Indent, FirstLine : -Indent}, false);
							}
						}
						else
						{
							this.Set_Ind({Left : undefined, FirstLine : undefined}, true);
						}
					}
				}
			}
		}
	}
};
Paragraph.prototype.Get_PresentationNumbering = function()
{
	this.Get_CompiledPr2(false);
	return this.PresentationPr.Bullet;
};
Paragraph.prototype.Remove_PresentationNumbering = function()
{
	var Bullet             = new AscFormat.CBullet();
	Bullet.bulletType      = new AscFormat.CBulletType();
	Bullet.bulletType.type = AscFormat.BULLET_TYPE_BULLET_NONE;
	this.Add_PresentationNumbering(Bullet);
};
Paragraph.prototype.Set_PresentationLevel = function(Level)
{
	if (this.Pr.Lvl != Level)
	{
		this.private_AddPrChange();
		AscCommon.History.Add(new CChangesParagraphPresentationPrLevel(this, this.Pr.Lvl, Level));
		this.Pr.Lvl                = Level;
		this.CompiledPr.NeedRecalc = true;
		this.Recalc_RunsCompiledPr();
		this.private_UpdateTrackRevisionOnChangeParaPr(true);
	}
};
Paragraph.prototype.GetBulletNum = function()
{
	var Level = this.PresentationPr.Level;
	var Bullet = this.PresentationPr.Bullet;

	var BulletNum = null;
	if (Bullet.IsNumbered())
	{
		var Prev = this.Prev;
		BulletNum = Bullet.Get_StartAt();
		while (null != Prev && type_Paragraph === Prev.GetType())
		{
			var PrevLevel = Prev.PresentationPr.Level;
			var PrevBullet = Prev.Get_PresentationNumbering();
			// If the previous paragraph is of a lower level, then it is not taken into account
			if (Level < PrevLevel)
			{
				Prev = Prev.Prev;
				continue;
			}
			else if (Level > PrevLevel)
				break;
			else if (PrevBullet.Get_Type() === Bullet.Get_Type() && Bullet.Get_StartAt() === PrevBullet.Get_StartAt())
			{
				if (true != Prev.IsEmpty())
					BulletNum++;

				Prev = Prev.Prev;
			}
			else
			{
				break;
			}
		}
	}
	return BulletNum;
};
Paragraph.prototype.IsEmptyWithBullet = function()
{
	if(this.IsEmpty())
	{
		var oBullet =  this.PresentationPr && this.PresentationPr.Bullet;
		if(oBullet)
		{
			if(!oBullet.IsNone())
			{
				return true;
			}
		}
	}
	return false;
};
//----------------------------------------------------------------------------------------------------------------------
/**
 * Form the final paragraph properties based on the style, possible numbering and direct settings.
 * Also take into account the settings of the previous and next paragraphs.
 */
Paragraph.prototype.Get_CompiledPr = function()
{
	var Pr = this.Get_CompiledPr2();
	if (!this.Parent)
		return Pr;

	// When forming the final paragraph settings, the previous and next paragraphs must be taken into account.
	// paragraphs. For example, to form the spacing between paragraphs.
	// max(Prev.After, Cur.Before) - the real value of the distance between paragraphs.
	// Therefore Prev.After = Prev.After (we do not change the value), and Cur.Before = max(Prev.After, Cur.Before) - Prev.After

	var StyleId = this.Style_Get();
	var NumPr   = this.GetNumPr();
	var FramePr = this.Get_FramePr();

	var PrevEl = this.GetPrevDocumentElement();
	var NextEl = this.GetNextDocumentElement();

	var oPrevParagraph = this.GetPrevParagraph();
	var oNextParagraph = this.GetNextParagraph();

	// The previous and next paragraphs are not necessarily exactly the previous and next ones. If this paragraph
	// is in a frame, then the previous and next must be searched only within the current frame, and if we are outside a frame, then
	// all paragraphs located in a frame must be skipped.
	if (undefined !== FramePr)
	{
		if (null === PrevEl || type_Paragraph !== PrevEl.GetType())
			PrevEl = null;
		else
		{
			var PrevFramePr = PrevEl.Get_FramePr();
			if (undefined === PrevFramePr || true !== FramePr.Compare(PrevFramePr))
				PrevEl = null;
		}

		if (null === NextEl || type_Paragraph !== NextEl.GetType())
			NextEl = null;
		else
		{
			var NextFramePr = NextEl.Get_FramePr();
			if (undefined === NextFramePr || true !== FramePr.Compare(NextFramePr))
				NextEl = null;
		}
	}
	else
	{
		while (PrevEl && PrevEl.IsParagraph() && undefined !== PrevEl.Get_FramePr())
			PrevEl = PrevEl.GetPrevDocumentElement();

		while (NextEl && NextEl.IsParagraph() && undefined !== NextEl.Get_FramePr())
			NextEl = NextEl.GetNextDocumentElement();
	}

	while (PrevEl && PrevEl.IsBlockLevelSdt())
	{
		PrevEl = PrevEl.GetLastElement();
	}

	if (PrevEl && PrevEl.IsParagraph())
	{
		var oPrevPr = PrevEl.Get_CompiledPr2(false).ParaPr;
		if (true === this.private_CompareBorderSettings(oPrevPr, Pr.ParaPr) && undefined === PrevEl.Get_SectionPr() && true !== Pr.ParaPr.PageBreakBefore)
		{
			Pr.ParaPr.Brd.First   = false;
			Pr.ParaPr.Brd.Between = oPrevPr.Brd.Between.Copy();
		}
		else
		{
			Pr.ParaPr.Brd.First = true;
		}
	}

	if (oPrevParagraph && StyleId === oPrevParagraph.Style_Get() && Pr.ParaPr.ContextualSpacing)
	{
		Pr.ParaPr.Spacing.Before = 0;
	}
	else if (null != PrevEl && type_Paragraph === PrevEl.GetType())
	{
		var PrevStyle      = PrevEl.Style_Get();
		var Prev_Pr        = PrevEl.Get_CompiledPr2(false).ParaPr;
		var Prev_After     = Prev_Pr.Spacing.After;
		var Prev_AfterAuto = Prev_Pr.Spacing.AfterAutoSpacing;
		var Cur_Before     = Pr.ParaPr.Spacing.Before;
		var Cur_BeforeAuto = Pr.ParaPr.Spacing.BeforeAutoSpacing;
		var Prev_NumPr     = PrevEl.GetNumPr();

		if (true === Cur_BeforeAuto && PrevStyle === StyleId && undefined != Prev_NumPr && undefined != NumPr && Prev_NumPr.NumId === NumPr.NumId)
			Pr.ParaPr.Spacing.Before = 0;
		else
		{
			Cur_Before = Pr.ParaPr.Spacing.CalculateBefore();
			Prev_After = Prev_Pr.Spacing.CalculateAfter();

			if ((true === Prev_Pr.ContextualSpacing
				&& PrevStyle === StyleId)
				|| (true === Prev_AfterAuto
				&& PrevStyle === StyleId
				&& undefined != Prev_NumPr
				&& undefined != NumPr
				&& Prev_NumPr.NumId === NumPr.NumId))
				Prev_After = 0;

			// w:doNotUseHTMLParagraphAutoSpacing: space after of the previous paragraph and space before
			// of this one add up instead of collapsing to the larger of the two. If either side uses automatic
			// spacing, keep the larger of the two: Word uses 5 pt for automatic spacing under this setting, the
			// editor 14 pt, so adding up would give 28 pt where Word gives 10 pt
			let oLogicDocument = this.GetLogicDocument();
			if (oLogicDocument
				&& oLogicDocument.IsDocumentEditor()
				&& oLogicDocument.GetDocumentSettings().DoNotUseHTMLParagraphAutoSpacing
				&& true !== Prev_AfterAuto
				&& true !== Cur_BeforeAuto)
				Pr.ParaPr.Spacing.Before = Cur_Before;
			else
				Pr.ParaPr.Spacing.Before = Math.max(Prev_After, Cur_Before) - Prev_After;
		}
	}
	else if (null === PrevEl)
	{
		if (true === this.IsTableCellContent() && true === Pr.ParaPr.ContextualSpacing)
		{
			var Cell = this.IsTableCellContent(true);
			if (Cell)
			{
				var PrevEl = Cell.GetLastElementInPrevCell();
				if ((null !== PrevEl && type_Paragraph === PrevEl.GetType() && PrevEl.Style_Get() === StyleId) || (null === PrevEl && undefined === StyleId))
				{
					Pr.ParaPr.Spacing.Before = 0;
				}
			}
		}
		else if (true === this.Parent.IsBlockLevelSdtContent() && true === Pr.ParaPr.ContextualSpacing)
		{
			var oPrevPara = null;
			var oSdt      = this.Parent.Parent;
			while (oSdt instanceof CBlockLevelSdt)
			{
				var oTempPrev = oSdt.Get_DocumentPrev();
				if (oTempPrev)
				{
					oPrevPara = oTempPrev.GetLastParagraph();
					break;
				}

				if (oSdt.Parent instanceof CDocumentContent && oSdt.Parent.Parent instanceof CBlockLevelSdt)
					oSdt = oSdt.Parent.Parent;
				else
					oSdt = null;
			}

			if ((null === oPrevPara && undefined === StyleId) || (oPrevPara && oPrevPara.Style_Get() === StyleId))
				Pr.ParaPr.Spacing.Before = 0;
		}
		else if (true === Pr.ParaPr.Spacing.BeforeAutoSpacing || !(this.bFromDocument === true))
		{
			Pr.ParaPr.Spacing.Before = 0;
		}
		else
		{
			Pr.ParaPr.Spacing.Before = Pr.ParaPr.Spacing.CalculateBefore()
		}
	}
	else if (type_Table === PrevEl.GetType())
	{
		Pr.ParaPr.Spacing.Before = Pr.ParaPr.Spacing.CalculateBefore()
	}

	var oTempNextEl = NextEl;
	while (oTempNextEl && oTempNextEl.IsBlockLevelSdt())
	{
		oTempNextEl = oTempNextEl.GetElement(0);
	}

	if (oTempNextEl && oTempNextEl.IsParagraph())
	{
		var oNextPr = oTempNextEl.Get_CompiledPr2(false).ParaPr;
		if (true === this.private_CompareBorderSettings(oNextPr, Pr.ParaPr) && undefined === this.Get_SectionPr() && (undefined === oTempNextEl.Get_SectionPr() || true !== oTempNextEl.IsEmpty()) && true !== oNextPr.PageBreakBefore)
			Pr.ParaPr.Brd.Last = false;
		else
			Pr.ParaPr.Brd.Last = true;
	}

	if (oNextParagraph && StyleId === oNextParagraph.Style_Get() && Pr.ParaPr.ContextualSpacing)
	{
		Pr.ParaPr.Spacing.After = 0;
	}
	else if (null != NextEl)
	{
		if (NextEl.IsParagraph())
		{
			var NextStyle       = NextEl.Style_Get();
			var Cur_After       = Pr.ParaPr.Spacing.After;
			var Cur_AfterAuto   = Pr.ParaPr.Spacing.AfterAutoSpacing;
			var Next_NumPr      = NextEl.GetNumPr();

			if (true === Cur_AfterAuto && NextStyle === StyleId && undefined != Next_NumPr && undefined != NumPr && Next_NumPr.NumId === NumPr.NumId)
				Pr.ParaPr.Spacing.After = 0;
			else
				Pr.ParaPr.Spacing.After = Pr.ParaPr.Spacing.CalculateAfter();
		}
		else if (NextEl.IsTable() || NextEl.IsBlockLevelSdt())
		{
			var oNextElFirstParagraph = NextEl.GetFirstParagraph();
			if (oNextElFirstParagraph)
			{
				var NextStyle       = oNextElFirstParagraph.Style_Get();
				let Next_Pr         = oNextElFirstParagraph.Get_CompiledPr2(false).ParaPr;
				var Next_Before     = oNextElFirstParagraph.Get_CompiledPr2(false).ParaPr.Spacing.Before;
				var Cur_After       = Pr.ParaPr.Spacing.After;
				var Cur_AfterAuto   = Pr.ParaPr.Spacing.AfterAutoSpacing;
				if (NextStyle === StyleId && true === Pr.ParaPr.ContextualSpacing)
				{
					Cur_After   = Pr.ParaPr.Spacing.CalculateAfter();
					Next_Before = Next_Pr.Spacing.CalculateBefore();

					Pr.ParaPr.Spacing.After = Math.max(Next_Before, Cur_After) - Cur_After;
				}
				else
				{
					Pr.ParaPr.Spacing.After = Pr.ParaPr.Spacing.CalculateAfter();
				}
			}
		}
	}
	else
	{
		if (true === this.IsTableCellContent() && true === Pr.ParaPr.ContextualSpacing)
		{
			var Cell = this.IsTableCellContent(true);
			if (Cell)
			{
				var NextEl = Cell.GetFirstElementInNextCell();
				if ((null !== NextEl && type_Paragraph === NextEl.GetType() && NextEl.Style_Get() === StyleId) || (null === NextEl && StyleId === undefined))
				{
					Pr.ParaPr.Spacing.After = 0;
				}
			}
		}
		else if (true === this.IsTableCellContent() && true === Pr.ParaPr.Spacing.AfterAutoSpacing)
		{
			Pr.ParaPr.Spacing.After = 0;
		}
		else if (this.Parent.IsBlockLevelSdtContent() && true === Pr.ParaPr.ContextualSpacing)
		{
			var oNextPara = null;
			var oSdt      = this.Parent.Parent;
			while (oSdt instanceof CBlockLevelSdt)
			{
				var oTempNext = oSdt.Get_DocumentNext();
				if (oTempNext)
				{
					oNextPara = oTempNext.GetFirstParagraph();
					break;
				}

				if (oSdt.Parent instanceof CDocumentContent && oSdt.Parent.Parent instanceof CBlockLevelSdt)
					oSdt = oSdt.Parent.Parent;
				else
					oSdt = null;
			}

			if ((null === oNextPara && undefined === StyleId) || (oNextPara && oNextPara.Style_Get() === StyleId))
				Pr.ParaPr.Spacing.After = 0;
		}
		else if (!(this.bFromDocument === true))
		{
			Pr.ParaPr.Spacing.After = 0;
		}
		else
		{
			Pr.ParaPr.Spacing.After = Pr.ParaPr.Spacing.CalculateAfter();
		}
	}

	return Pr;
};
Paragraph.prototype.getCompiledPr = function()
{
	return this.Get_CompiledPr();
};
Paragraph.prototype.Recalc_CompiledPr = function()
{
	this.CompiledPr.NeedRecalc = true;
};
/**
 * Report that the compiled paragraph settings need to be recalculated
 * @param {boolean} isForce - recalculate right now without additional checks
 */
Paragraph.prototype.RecalcCompiledPr = function(isForce)
{
	this.CompiledPr.NeedRecalc = true;

	if (isForce && this.bFromDocument)
		this.private_CompileParaPr(true);
};
Paragraph.prototype.Recalc_RunsCompiledPr = function()
{
	var Count = this.Content.length;
	for (var Pos = 0; Pos < Count; Pos++)
	{
		var Element = this.Content[Pos];

		if (Element.Recalc_RunsCompiledPr)
			Element.Recalc_RunsCompiledPr();
	}
};
/**
 * Form the final paragraph properties based on the style, possible numbering and direct settings.
 * Without recalculating the spacing between paragraphs.
 */
Paragraph.prototype.Get_CompiledPr2 = function(bCopy)
{
	this.private_CompileParaPr();

	if (false === bCopy)
		return this.CompiledPr.Pr;
	else
	{
		// Return a copy of the object so that nobody changes the compiled style settings from outside
		var Pr    = {};
		Pr.TextPr = this.CompiledPr.Pr.TextPr.Copy();
		Pr.ParaPr = this.CompiledPr.Pr.ParaPr.Copy();
		return Pr;
	}
};
Paragraph.prototype.private_CompileParaPr = function(isForce)
{
	if (!this.CompiledPr.NeedRecalc)
		return;
	
	let logicDocument = this.GetLogicDocument();
	if (logicDocument
		&& logicDocument.IsDocumentEditor()
		&& logicDocument.CompileStyleOnLoad)
		isForce = true;

	if (this.Parent && (isForce || (true !== AscCommon.g_oIdCounter.m_bLoad && true !== AscCommon.g_oIdCounter.m_bRead)))
	{
		this.CompiledPr.Pr = this.Internal_CompileParaPr2();
		if (!this.bFromDocument)
		{
			this.PresentationPr.Level  = AscFormat.isRealNumber(this.Pr.Lvl) ? this.Pr.Lvl : 0;
			this.PresentationPr.Bullet = this.CompiledPr.Pr.ParaPr.Get_PresentationBullet(this.Get_Theme(), this.Get_ColorMap());
			this.Numbering.Bullet      = this.PresentationPr.Bullet;
			this.CompiledPr.Pr.ParaPr.Lvl = this.PresentationPr.Level;
		}

		if (isForce && (true === AscCommon.g_oIdCounter.m_bLoad || true === AscCommon.g_oIdCounter.m_bRead))
			this.CompiledPr.NeedRecalc = true;
		else
			this.CompiledPr.NeedRecalc = false;
	}
	else
	{
		if (undefined === this.CompiledPr.Pr || null === this.CompiledPr.Pr)
		{
			this.CompiledPr.Pr = {
				ParaPr : g_oDocumentDefaultParaPr,
				TextPr : g_oDocumentDefaultTextPr
			};

			this.CompiledPr.Pr.ParaPr.StyleTabs  = new CParaTabs();
			this.CompiledPr.Pr.ParaPr.StyleNumPr = undefined;
		}
		this.CompiledPr.NeedRecalc = true;
	}
};
/**
 * Form the final paragraph properties based on the style, possible numbering and direct settings.
 */
Paragraph.prototype.Internal_CompileParaPr2 = function()
{
	if (this.bFromDocument)
	{
		var Styles     = this.Parent.Get_Styles();
		var Numbering  = this.Parent.GetNumbering();
		var TableStyle = this.Parent.Get_TableStyleForPara();
		var ShapeStyle = this.Parent.Get_ShapeStyleForPara();
		var StyleId    = this.Style_Get();

		// Read the properties for the current style
		var Pr = Styles.Get_Pr(StyleId, styletype_Paragraph, TableStyle, ShapeStyle);
		// If numbering was set in the style, save this in a special field
		if (undefined != Pr.ParaPr.NumPr)
			Pr.ParaPr.StyleNumPr = Pr.ParaPr.NumPr.Copy();

		var Lvl = -1;
		if (this.Pr.NumPr)
		{
			if (this.Pr.NumPr.IsValid())
			{
				Lvl = this.Pr.NumPr.Lvl;
				if (undefined === Lvl)
					Lvl = 0;

				if (Lvl >= 0 && Lvl <= 8)
				{
					Pr.ParaPr.Merge(Numbering.GetParaPr(this.Pr.NumPr.NumId, this.Pr.NumPr.Lvl));
				}
				else
				{
					Lvl             = -1;
					Pr.ParaPr.NumPr = undefined;
				}
			}
			else if (this.Pr.NumPr.IsZero())
			{
				// Zero numbering is treated as cancelling numbering by hierarchy
				Lvl             = -1;
				Pr.ParaPr.NumPr = undefined;

				Pr.ParaPr.Ind.Left      = 0;
				Pr.ParaPr.Ind.FirstLine = 0;
			}
		}
		else if (Pr.ParaPr.NumPr && Pr.ParaPr.NumPr.IsValid())
		{
			let num = Numbering.GetNum(Pr.ParaPr.NumPr.NumId);

			let _styleId = StyleId;
			
			// MSWord does not follow the specification, and does not look for the level number by style
			// Lvl = oNum.GetLvlByStyle(_StyleId);
			let _Lvl = Pr.ParaPr.NumPr.Lvl ? Pr.ParaPr.NumPr.Lvl : 0;

			let lvlPStyle = num.GetLvl(_Lvl).GetPStyle();
			if (lvlPStyle === _styleId)
			{
				Lvl = _Lvl;
			}
			else
			{
				let passedStyles       = {};
				passedStyles[_styleId] = true;
				while (true)
				{
					let style = Styles.Get(_styleId);
					if (!style)
						break;
					
					_styleId = style.GetBasedOn();
					if (!_styleId || passedStyles[_styleId])
						break;
					
					passedStyles[_styleId] = true;
					
					// Lvl = oNum.GetLvlByStyle(_StyleId);
					if (lvlPStyle === _styleId)
					{
						Lvl = _Lvl;
						break;
					}
				}
			}

			if (-1 === Lvl)
				Pr.ParaPr.NumPr = undefined;
		}

		Pr.ParaPr.StyleTabs = ( undefined != Pr.ParaPr.Tabs ? Pr.ParaPr.Tabs.Copy() : new CParaTabs() );

		// Copy the direct paragraph settings.
		Pr.ParaPr.Merge(this.Pr);
		Pr.ParaPr.CheckBorderSpaces();
		
		if (this.IsInFixedForm())
		{
			let oForm = this.GetInnerForm();
			Pr.ParaPr.Merge(oForm && oForm.IsCheckBox() ? AscWord.DEFAULT_PARAPR_FIXED_CHECKBOXFORM : AscWord.DEFAULT_PARAPR_FIXED_TEXTFORM);
		}

		if (-1 != Lvl && undefined != Pr.ParaPr.NumPr)
			Pr.ParaPr.NumPr.Lvl = Lvl;
		else
			Pr.ParaPr.NumPr = undefined;
		
		let logicDocument = this.GetLogicDocument();
		if (logicDocument && logicDocument.IsDocumentEditor())
		{
			let left = Pr.ParaPr.Ind.Left;
			Pr.ParaPr.Ind.Left  = logicDocument.Layout.calculateIndent(Pr.ParaPr.Ind.Left, this);
			Pr.ParaPr.Ind.Right = logicDocument.Layout.calculateIndent(Pr.ParaPr.Ind.Right, this);
			Pr.ParaPr.Ind.FirstLine = logicDocument.Layout.calculateIndent(left + Pr.ParaPr.Ind.FirstLine, this) - Pr.ParaPr.Ind.Left;
		}
		
		return Pr;
	}
	else
	{
		return this.Internal_CompiledParaPrPresentation();
	}
};
Paragraph.prototype.Internal_CompiledParaPrPresentation = function(Lvl, bNoMergeDefault)
{
	let _Lvl        = AscFormat.isRealNumber(Lvl) ? Lvl : (AscFormat.isRealNumber(this.Pr.Lvl) ? this.Pr.Lvl : 0);
	let styleObject = this.Parent.Get_Styles(_Lvl);
	if(!styleObject || !styleObject.styles)
	{
		return {ParaPr : g_oDocumentDefaultParaPr, TextPr : g_oDocumentDefaultTextPr};
	}
	let Styles      = styleObject.styles;

	let Pr = Styles.Get_Pr(styleObject.lastId, styletype_Paragraph, null);
	let TableStyle = this.Parent.Get_TableStyleForPara();
	if (TableStyle && TableStyle.TextPr)
	{
		Pr.TextPr.Merge(TableStyle.TextPr);
	}
	Pr.ParaPr.StyleTabs = ( Pr.ParaPr.Tabs ? Pr.ParaPr.Tabs.Copy() : new CParaTabs() );

	if(!(bNoMergeDefault === true))
	{
		Pr.ParaPr.Merge(this.Pr);
		if (this.Pr.DefaultRunPr)
			Pr.TextPr.Merge(this.Pr.DefaultRunPr);
	}
	Pr.TextPr.Color.Auto = false;
	
	let logicDocument = this.GetLogicDocument();
	if (logicDocument && logicDocument.IsDocumentEditor() && Pr.ParaPr.Bidi)
	{
		if (AscCommon.align_Left === Pr.ParaPr.Jc)
			Pr.ParaPr.Jc = AscCommon.align_Right;
		else if (AscCommon.align_Right === Pr.ParaPr.Jc)
			Pr.ParaPr.Jc = AscCommon.align_Left;
	}

	if (Pr.ParaPr.Bidi && !(logicDocument && logicDocument.IsDocumentEditor()))
	{
		let jcExplicit = false;

		if (!(bNoMergeDefault === true) && this.Pr.Jc !== undefined)
		{
			jcExplicit = true;
		}

		if (!jcExplicit)
		{
			let sid = styleObject.lastId;
			let visited = {};
			while (sid && !visited[sid])
			{
				visited[sid] = true;
				let style = Styles.Style[sid];
				if (!style)
					break;
				if (style.ParaPr && style.ParaPr.Jc !== undefined)
				{
					jcExplicit = true;
					break;
				}
				sid = style.BasedOn;
			}
		}

		if (!jcExplicit)
		{
			Pr.ParaPr.Jc = AscCommon.align_Right;
		}
	}

	return Pr;
};
Paragraph.prototype.getCompiledPrFromStyle = function()
{
	let parent = this.Parent;
	
	let styleManager = parent.Get_Styles();
	let tableStyle   = parent.Get_TableStyleForPara();
	let shapeStyle   = parent.Get_ShapeStyleForPara();
	let styleId      = this.Style_Get();
	
	return styleManager.Get_Pr(styleId, styletype_Paragraph, tableStyle, shapeStyle);
};
/**
 * Tell the paragraph that it will need to recalculate the compiled style
 * (This can happen if this paragraph has numbering or a style set,
 * which are changed in some external way)
 */
Paragraph.prototype.Recalc_CompileParaPr = function()
{
	this.CompiledPr.NeedRecalc = true;
};
Paragraph.prototype.IsParaPrCompiled = function()
{
	return !this.CompiledPr.NeedRecalc;
};
Paragraph.prototype.GetDirectTextPr = function()
{
	var TextPr;
	if (true === this.ApplyToAll)
	{
		var oState = this.SaveSelectionState();
		this.SelectAll(1);

		var Count    = this.Content.length;
		var StartPos = 0;
		while (true === this.Content[StartPos].IsSelectionEmpty() && StartPos < Count)
			StartPos++;

		TextPr = this.Content[StartPos].GetDirectTextPr();

		this.LoadSelectionState(oState);
	}
	else
	{
		if (true === this.Selection.Use)
		{
			var StartPos = this.Selection.StartPos;
			var EndPos   = this.Selection.EndPos;

			if (StartPos > EndPos)
			{
				StartPos = this.Selection.EndPos;
				EndPos   = this.Selection.StartPos;
			}

			while (true === this.Content[StartPos].IsSelectionEmpty() && StartPos < EndPos)
				StartPos++;

			TextPr = this.Content[StartPos].GetDirectTextPr();
		}
		else
		{
			TextPr = this.Content[this.CurPos.ContentPos].GetDirectTextPr();
		}
	}

	if (TextPr)
		TextPr = TextPr.Copy();
	else
		TextPr = new CTextPr();

	return TextPr;
};
/**
 * Get the direct paragraph settings
 * @param [isCopy=true] whether to copy the settings
 * @returns {CParaPr}
 */
Paragraph.prototype.GetDirectParaPr = function(isCopy)
{
	if (false === isCopy)
		return this.Pr;

	return this.Pr.Copy();
};
Paragraph.prototype.GetCompiledParaPr = function(copy)
{
	return this.Get_CompiledPr2(copy).ParaPr;
};
Paragraph.prototype.PasteFormatting = function(oData)
{
	if(!oData)
		return;
	let oTextPr = oData.TextPr;
	let oParaPr = oData.ParaPr;
	// Always apply the text settings
	if (oTextPr)
	{
		var oParaTextPr = new ParaTextPr();
		oParaTextPr.Value.Set_FromObject(oTextPr, true);
		this.Add(oParaTextPr);
	}

	// Apply the paragraph settings
	if (oParaPr)
	{
		this.Set_ContextualSpacing(oParaPr.ContextualSpacing);

		if (oParaPr.Ind)
			this.Set_Ind(oParaPr.Ind, true);
		else
			this.Set_Ind(new CParaInd(), true);

		this.Set_Align(oParaPr.Jc);
		this.Set_KeepLines(oParaPr.KeepLines);
		this.Set_KeepNext(oParaPr.KeepNext);
		this.Set_PageBreakBefore(oParaPr.PageBreakBefore);

		if (oParaPr.Spacing)
			this.Set_Spacing(oParaPr.Spacing, true);
		else
			this.Set_Spacing(new AscWord.ParaSpacing(), true);

		if (oParaPr.Shd)
			this.Set_Shd(oParaPr.Shd, true);
		else
			this.Set_Shd(undefined);

		this.Set_WidowControl(oParaPr.WidowControl);

		if (oParaPr.Tabs)
			this.Set_Tabs(oParaPr.Tabs);
		else
			this.Set_Tabs(new CParaTabs());


		if (this.bFromDocument)
		{
			if (oParaPr.NumPr)
				this.SetNumPr(oParaPr.NumPr.NumId, oParaPr.NumPr.Lvl);
			else
				this.RemoveNumPr();

			if (oParaPr.PStyle)
				this.Style_Add(oParaPr.PStyle, true);
			else
				this.Style_Remove();

			if (oParaPr.Brd)
				this.Set_Borders(oParaPr.Brd);
		}
		else
		{
			this.Set_Bullet(oParaPr.Bullet);
		}
	}
};
Paragraph.prototype.Style_Get = function()
{
	if (undefined !== this.Pr.PStyle)
		return this.Pr.PStyle;

	return undefined;
};
Paragraph.prototype.Style_Add = function(Id, bDoNotDeleteProps)
{
	this.RecalcInfo.Set_Type_0(pararecalc_0_All);

	if (undefined !== this.Pr.PStyle)
		this.Style_Remove();

	if (null === Id || (undefined === Id && true === bDoNotDeleteProps))
		return;

	var oDefParaId = this.LogicDocument ? this.LogicDocument.Get_Styles().Get_Default_Paragraph() : null;

	// Need to recalculate the final style of the paragraph itself and of all text blocks
	this.CompiledPr.NeedRecalc = true;
	this.Recalc_RunsCompiledPr();

	// If the style is the default style for a paragraph, then it does not need to be written.
	if (Id !== oDefParaId && undefined !== Id)
		this.SetPStyle(Id);

	if (true === bDoNotDeleteProps)
		return;

	// TODO: As elements are added to the paragraph and text styles, add their handling here.

	// When a style is set, the drop cap (frame) properties are always reset
	if (undefined !== this.Get_FramePr())
	{
		this.Set_FramePr(undefined, true);
		this.Clear_TextFormatting();
	}

	// Do not remove formatting when adding a list to this paragraph
	var DefNumId = this.LogicDocument ? this.LogicDocument.Get_Styles().Get_Default_ParaList() : null;
	if (Id !== DefNumId)
	{
		this.SetNumPr(undefined);
		this.Set_ContextualSpacing(undefined);
		this.Set_Ind(new CParaInd(), true);
		this.Set_Align(undefined);
		this.Set_KeepLines(undefined);
		this.Set_KeepNext(undefined);
		this.Set_PageBreakBefore(undefined);
		this.Set_Spacing(new AscWord.ParaSpacing(), true);
		this.Set_Shd(undefined, true);
		this.Set_WidowControl(undefined);
		this.Set_Tabs(undefined);
		this.Set_Border(undefined, AscDFH.historyitem_Paragraph_Borders_Between);
		this.Set_Border(undefined, AscDFH.historyitem_Paragraph_Borders_Bottom);
		this.Set_Border(undefined, AscDFH.historyitem_Paragraph_Borders_Left);
		this.Set_Border(undefined, AscDFH.historyitem_Paragraph_Borders_Right);
		this.Set_Border(undefined, AscDFH.historyitem_Paragraph_Borders_Top);
	}
};
/**
 * Adding a style to a paragraph on opening and copying
 */
Paragraph.prototype.SetPStyle = function(styleId)
{
	if (!styleId)
		styleId = undefined;
	
	if (this.Pr.PStyle === styleId)
		return;
	
	this.private_AddPrChange();
	
	AscCommon.History.Add(new CChangesParagraphPStyle(this, this.Pr.PStyle, styleId));
	this.Pr.PStyle = styleId;
	
	this.RecalcCompiledPr();
	this.private_UpdateTrackRevisionOnChangeParaPr(true);
	this.private_RefreshNumbering();
	this.UpdateDocumentOutline();
};
Paragraph.prototype.Style_Remove = function()
{
	if (undefined != this.Pr.PStyle)
	{
		this.private_AddPrChange();
		AscCommon.History.Add(new CChangesParagraphPStyle(this, this.Pr.PStyle, undefined));
		this.Pr.PStyle = undefined;
		this.UpdateDocumentOutline();
		this.private_RefreshNumbering();
	}

	// Need to recalculate the final style
	this.CompiledPr.NeedRecalc = true;
	this.Recalc_RunsCompiledPr();
	this.private_UpdateTrackRevisionOnChangeParaPr(true);
};
/**
 * Check whether the cursor is at the end of the paragraph
 */
Paragraph.prototype.IsCursorAtEnd = function(_ContentPos)
{
	// Just try to move right from the current position, if we cannot, it means
	// we are standing at the end of the paragraph.

	var ContentPos = ( undefined === _ContentPos ? this.Get_ParaContentPos(false, false) : _ContentPos );
	var SearchPos  = new CParagraphSearchPos();

	this.Get_RightPos(SearchPos, ContentPos, false);

	if (true === SearchPos.Found)
		return false;
	else
		return true;
};
/**
 * Check whether the cursor is at the start of the paragraph
 */
Paragraph.prototype.IsCursorAtBegin = function(_ContentPos, bCheckAnchors)
{
	// Just try to move right from the current position, if we cannot, it means
	// we are standing at the end of the paragraph.

	var ContentPos = ( undefined === _ContentPos ? this.Get_ParaContentPos(false, false) : _ContentPos );
	var SearchPos  = new CParagraphSearchPos();
	if (true === bCheckAnchors)
		SearchPos.SetCheckAnchors();

	this.Get_LeftPos(SearchPos, ContentPos);

	if (true === SearchPos.Found)
		return false;
	else
		return true;
};
/**
 * Check whether the selection starts at the start of the paragraph
 */
Paragraph.prototype.IsSelectionFromStart = function(bCheckAnchors)
{
	if (true === this.IsSelectionUse())
	{
		var StartPos = this.Get_ParaContentPos(true, true);
		var EndPos   = this.Get_ParaContentPos(true, false);

		if (StartPos.Compare(EndPos) > 0)
			StartPos = EndPos;

		return (true === this.IsCursorAtBegin(StartPos, bCheckAnchors));
	}

	return false;
};
/**
 * Clearing the paragraph formatting
 */
Paragraph.prototype.Clear_Formatting = function()
{
	if (this.bFromDocument && this.Parent)
	{
		var oStyles    = this.Parent.Get_Styles();
		var oHdrFtr    = this.Parent.IsHdrFtr(true);
		var isFootnote = this.Parent.IsFootnote();
		if (null !== oHdrFtr)
		{
			var sHdrFtrStyleId = null;
			if (AscCommon.hdrftr_Header === oHdrFtr.Type)
				sHdrFtrStyleId = oStyles.Get_Default_Header();
			else
				sHdrFtrStyleId = oStyles.Get_Default_Footer();

			if (null !== sHdrFtrStyleId)
				this.Style_Add(sHdrFtrStyleId, true);
			else
				this.Style_Remove();
		}
		else if (isFootnote)
		{
			var sFootnoteStyleId = oStyles.GetDefaultFootnoteText();
			if (sFootnoteStyleId)
				this.Style_Add(sFootnoteStyleId, true);
			else
				this.Style_Remove();
		}
		else
		{
			this.Style_Remove();
		}

		this.RemoveNumPr();
	}

	this.Set_ContextualSpacing(undefined);
	this.Set_Ind(new CParaInd(), true);
	this.Set_Align(undefined, false);
	this.Set_KeepLines(undefined);
	this.Set_KeepNext(undefined);
	this.Set_PageBreakBefore(undefined);
	this.Set_Spacing(new AscWord.ParaSpacing(), true);
	this.Set_Shd(new CDocumentShd(), true);
	this.Set_WidowControl(undefined);
	this.Set_Tabs(new CParaTabs());
	this.Set_Border(undefined, AscDFH.historyitem_Paragraph_Borders_Between);
	this.Set_Border(undefined, AscDFH.historyitem_Paragraph_Borders_Bottom);
	this.Set_Border(undefined, AscDFH.historyitem_Paragraph_Borders_Left);
	this.Set_Border(undefined, AscDFH.historyitem_Paragraph_Borders_Right);
	this.Set_Border(undefined, AscDFH.historyitem_Paragraph_Borders_Top);
	if (!(this.bFromDocument === true))
	{
		this.Set_Bullet(undefined);
	}
	// Need to recalculate the final style
	this.CompiledPr.NeedRecalc = true;
};
Paragraph.prototype.Clear_TextFormatting = function(bHighlight)
{
	var sDefHyperlink = null;
	if (this.bFromDocument && this.LogicDocument)
	{
		sDefHyperlink = this.LogicDocument.GetStyles().GetDefaultHyperlink();
	}

	for (var Index = 0; Index < this.Content.length; Index++)
	{
		var Item = this.Content[Index];
		Item.Clear_TextFormatting(sDefHyperlink, bHighlight);
	}

	this.TextPr.Clear_Style();
};
Paragraph.prototype.Set_Ind = function(Ind, bDeleteUndefined)
{
	if (undefined === this.Pr.Ind)
		this.Pr.Ind = new CParaInd();

	if (( undefined != Ind.FirstLine || true === bDeleteUndefined ) && this.Pr.Ind.FirstLine !== Ind.FirstLine)
	{
		this.private_AddPrChange();
		AscCommon.History.Add(new CChangesParagraphIndFirst(this, this.Pr.Ind.FirstLine, Ind.FirstLine));
		this.Pr.Ind.FirstLine = Ind.FirstLine;
	}

	if (( undefined != Ind.Left || true === bDeleteUndefined ) && this.Pr.Ind.Left !== Ind.Left)
	{
		this.private_AddPrChange();
		AscCommon.History.Add(new CChangesParagraphIndLeft(this, this.Pr.Ind.Left, Ind.Left));
		this.Pr.Ind.Left = Ind.Left;
	}

	if (( undefined != Ind.Right || true === bDeleteUndefined ) && this.Pr.Ind.Right !== Ind.Right)
	{
		this.private_AddPrChange();
		AscCommon.History.Add(new CChangesParagraphIndRight(this, this.Pr.Ind.Right, Ind.Right));
		this.Pr.Ind.Right = Ind.Right;
	}

	// Need to recalculate the final style
	this.CompiledPr.NeedRecalc = true;
	this.private_UpdateTrackRevisionOnChangeParaPr(true);
};
Paragraph.prototype.Set_Spacing = function(Spacing, bDeleteUndefined)
{
	if (undefined === this.Pr.Spacing)
		this.Pr.Spacing = new AscWord.ParaSpacing();

	if (( undefined != Spacing.Line || true === bDeleteUndefined ) && this.Pr.Spacing.Line !== Spacing.Line)
	{
		var LineValue = Spacing.Line;

		if (undefined !== Spacing.Line)
		{
			// TODO: A correction of the value is made here, because when working with a drop cap, values may appear
			//       that are written incorrectly to the file, since in docx this value has the Twips type. Such a
			//       correction should be moved to a separate function and added to all parameters.
			if ((undefined !== Spacing.LineRule && Spacing.LineRule !== linerule_Auto)
				|| (undefined === Spacing.LineRule && (linerule_Exact === this.Pr.Spacing.LineRule || linerule_AtLeast === this.Pr.Spacing.LineRule)))
				LineValue = AscCommon.CorrectMMToTwips(((Spacing.Line / 25.4 * 72 * 20) | 0) * 25.4 / 20 / 72);
		}

		this.private_AddPrChange();
		AscCommon.History.Add(new CChangesParagraphSpacingLine(this, this.Pr.Spacing.Line, LineValue));
		this.Pr.Spacing.Line = LineValue;
	}

	if (( undefined != Spacing.LineRule || true === bDeleteUndefined ) && this.Pr.Spacing.LineRule !== Spacing.LineRule)
	{
		this.private_AddPrChange();
		AscCommon.History.Add(new CChangesParagraphSpacingLineRule(this, this.Pr.Spacing.LineRule, Spacing.LineRule));
		this.Pr.Spacing.LineRule = Spacing.LineRule;
	}

	if (( undefined != Spacing.Before || true === bDeleteUndefined ) && this.Pr.Spacing.Before !== Spacing.Before)
	{
		this.private_AddPrChange();
		AscCommon.History.Add(new CChangesParagraphSpacingBefore(this, this.Pr.Spacing.Before, Spacing.Before));
		this.Pr.Spacing.Before = Spacing.Before;
	}

	if (( undefined != Spacing.After || true === bDeleteUndefined ) && this.Pr.Spacing.After !== Spacing.After)
	{
		this.private_AddPrChange();
		AscCommon.History.Add(new CChangesParagraphSpacingAfter(this, this.Pr.Spacing.After, Spacing.After));
		this.Pr.Spacing.After = Spacing.After;
	}

	if (( undefined != Spacing.AfterAutoSpacing || true === bDeleteUndefined ) && this.Pr.Spacing.AfterAutoSpacing !== Spacing.AfterAutoSpacing)
	{
		this.private_AddPrChange();
		AscCommon.History.Add(new CChangesParagraphSpacingAfterAutoSpacing(this, this.Pr.Spacing.AfterAutoSpacing, Spacing.AfterAutoSpacing));
		this.Pr.Spacing.AfterAutoSpacing = Spacing.AfterAutoSpacing;
	}

	if (( undefined != Spacing.BeforeAutoSpacing || true === bDeleteUndefined ) && this.Pr.Spacing.BeforeAutoSpacing !== Spacing.BeforeAutoSpacing)
	{
		this.private_AddPrChange();
		AscCommon.History.Add(new CChangesParagraphSpacingBeforeAutoSpacing(this, this.Pr.Spacing.BeforeAutoSpacing, Spacing.BeforeAutoSpacing));
		this.Pr.Spacing.BeforeAutoSpacing = Spacing.BeforeAutoSpacing;
	}
	
	if (null === Spacing.BeforeLines || (bDeleteUndefined && undefined === Spacing.BeforeLines))
	{
		this.private_AddPrChange();
		AscCommon.History.Add(new CChangesParagraphSpacingBeforeLines(this, this.Pr.Spacing.BeforeLines, undefined));
		this.Pr.Spacing.BeforeLines = Spacing.BeforeLines;
	}
	else if (undefined !== Spacing.BeforeLines && Spacing.BeforeLines !== this.Pr.Spacing.BeforeLines)
	{
		this.private_AddPrChange();
		AscCommon.History.Add(new CChangesParagraphSpacingBeforeLines(this, this.Pr.Spacing.BeforeLines, Spacing.BeforeLines));
		this.Pr.Spacing.BeforeLines = Spacing.BeforeLines;
	}

	if (null === Spacing.AfterLines || (bDeleteUndefined && undefined === Spacing.AfterLines))
	{
		this.private_AddPrChange();
		AscCommon.History.Add(new CChangesParagraphSpacingAfterLines(this, this.Pr.Spacing.AfterLines, undefined));
		this.Pr.Spacing.AfterLines = Spacing.AfterLines;
	}
	else if (undefined !== Spacing.AfterLines && Spacing.AfterLines !== this.Pr.Spacing.AfterLines)
	{
		this.private_AddPrChange();
		AscCommon.History.Add(new CChangesParagraphSpacingAfterLines(this, this.Pr.Spacing.AfterLines, Spacing.AfterLines));
		this.Pr.Spacing.AfterLines = Spacing.AfterLines;
	}

	// Need to recalculate the final style
	this.CompiledPr.NeedRecalc = true;
	this.private_UpdateTrackRevisionOnChangeParaPr(true);
};
Paragraph.prototype.Set_Align = function(Align)
{
	if (this.Pr.Jc != Align)
	{
		this.private_AddPrChange();

		AscCommon.History.Add(new CChangesParagraphAlign(this, this.Pr.Jc, Align));
		this.Pr.Jc = Align;

		// Need to recalculate the final style
		this.CompiledPr.NeedRecalc = true;
		this.private_UpdateTrackRevisionOnChangeParaPr(true);

		for (var nIndex = 0, nCount = this.Content.length; nIndex < nCount; ++nIndex)
		{
			var oElement = this.Content[nIndex];
			if (para_Math === oElement.Type && true !== oElement.Is_Inline())
				oElement.Set_Align(Align);
		}
	}
};
Paragraph.prototype.Set_DefaultTabSize = function(TabSize)
{
	if (this.Pr.DefaultTab != TabSize)
	{
		this.private_AddPrChange();

		AscCommon.History.Add(new CChangesParagraphDefaultTabSize(this, this.Pr.DefaultTab, TabSize));
		this.Pr.DefaultTab = TabSize;

		// Need to recalculate the final style
		this.CompiledPr.NeedRecalc = true;
		this.private_UpdateTrackRevisionOnChangeParaPr(true);

	}
};
Paragraph.prototype.Set_Shd = function(_Shd, bDeleteUndefined)
{
	if (undefined === _Shd)
	{
		if (undefined != this.Pr.Shd)
		{
			this.private_AddPrChange();
			AscCommon.History.Add(new CChangesParagraphShd(this, this.Pr.Shd, undefined));
			this.Pr.Shd = undefined;
		}
	}
	else
	{
		var Shd = new CDocumentShd();
		Shd.Set_FromObject(_Shd);

		if (undefined === this.Pr.Shd)
		{
			this.Pr.Shd = new CDocumentShd();
			AscCommon.History.Add(new CChangesParagraphShd(this, undefined, this.Pr.Shd));
		}

		if (( undefined != Shd.Value || true === bDeleteUndefined ) && this.Pr.Shd.Value !== Shd.Value)
		{
			this.private_AddPrChange();
			AscCommon.History.Add(new CChangesParagraphShdValue(this, this.Pr.Shd.Value, Shd.Value));
			this.Pr.Shd.Value = Shd.Value;
		}

		if (undefined != Shd.Color || true === bDeleteUndefined)
		{
			this.private_AddPrChange();
			AscCommon.History.Add(new CChangesParagraphShdColor(this, this.Pr.Shd.Color, Shd.Color));
			this.Pr.Shd.Color = Shd.Color;
		}

		if (undefined != Shd.Unifill || true === bDeleteUndefined)
		{
			this.private_AddPrChange();
			AscCommon.History.Add(new CChangesParagraphShdUnifill(this, this.Pr.Shd.Unifill, Shd.Unifill));
			this.Pr.Shd.Unifill = Shd.Unifill;
		}

		if (Shd.ThemeFill || true === bDeleteUndefined)
		{
			var oThemeFill = Shd.ThemeFill ? Shd.ThemeFill.createDuplicate() : undefined;
			this.private_AddPrChange();
			AscCommon.History.Add(new CChangesParagraphShdThemeFill(this, this.Pr.Shd.ThemeFill, oThemeFill));
			this.Pr.Shd.ThemeFill = oThemeFill;
		}

		if (Shd.Fill || true === bDeleteUndefined)
		{
			this.private_AddPrChange();
			AscCommon.History.Add(new CChangesParagraphShdFill(this, this.Pr.Shd.Fill, Shd.Fill));
			this.Pr.Shd.Fill = Shd.Fill;
		}
	}

	// Need to recalculate the final style
	this.CompiledPr.NeedRecalc = true;
	this.private_UpdateTrackRevisionOnChangeParaPr(true);
};
Paragraph.prototype.Set_Tabs = function(Tabs)
{
	if (Tabs != this.Pr.Tabs)
	{
		var _Tabs = Tabs ? new CParaTabs() : Tabs;

		if (Tabs)
		{
			var StyleTabs = this.Get_CompiledPr2(false).ParaPr.StyleTabs;

			// 1. Look for the tabs that are already in the style (such ones do not need to be added)
			for (var Index = 0; Index < Tabs.Tabs.length; Index++)
			{
				var Value = StyleTabs.Get_Value(Tabs.Tabs[Index].Pos);
				if (-1 === Value)
					_Tabs.Add(Tabs.Tabs[Index]);
			}

			// 2. Look for the tabs in the style that need to be cancelled
			for (var Index = 0; Index < StyleTabs.Tabs.length; Index++)
			{
				var Value = _Tabs.Get_Value(StyleTabs.Tabs[Index].Pos);
				if (tab_Clear != StyleTabs.Tabs[Index] && -1 === Value)
					_Tabs.Add(new CParaTab(tab_Clear, StyleTabs.Tabs[Index].Pos));
			}
		}

		this.private_AddPrChange();
		AscCommon.History.Add(new CChangesParagraphTabs(this, this.Pr.Tabs, _Tabs));
		this.Pr.Tabs = _Tabs;

		// Need to recalculate the final style
		this.CompiledPr.NeedRecalc = true;
		this.private_UpdateTrackRevisionOnChangeParaPr(true);
	}
};
Paragraph.prototype.Set_ContextualSpacing = function(Value)
{
	if (Value != this.Pr.ContextualSpacing)
	{
		this.private_AddPrChange();
		AscCommon.History.Add(new CChangesParagraphContextualSpacing(this, this.Pr.ContextualSpacing, Value));
		this.Pr.ContextualSpacing = Value;

		// Need to recalculate the final style
		this.CompiledPr.NeedRecalc = true;
		this.private_UpdateTrackRevisionOnChangeParaPr(true);
	}
};
Paragraph.prototype.Set_PageBreakBefore = function(Value)
{
	if (Value != this.Pr.PageBreakBefore)
	{
		this.private_AddPrChange();
		AscCommon.History.Add(new CChangesParagraphPageBreakBefore(this, this.Pr.PageBreakBefore, Value));
		this.Pr.PageBreakBefore = Value;

		// Need to recalculate the final style
		this.CompiledPr.NeedRecalc = true;
		this.private_UpdateTrackRevisionOnChangeParaPr(true);
	}
};
Paragraph.prototype.Set_KeepLines = function(Value)
{
	if (Value != this.Pr.KeepLines)
	{
		this.private_AddPrChange();
		AscCommon.History.Add(new CChangesParagraphKeepLines(this, this.Pr.KeepLines, Value));
		this.Pr.KeepLines = Value;

		// Need to recalculate the final style
		this.CompiledPr.NeedRecalc = true;
		this.private_UpdateTrackRevisionOnChangeParaPr(true);
	}
};
Paragraph.prototype.Set_KeepNext = function(Value)
{
	if (Value != this.Pr.KeepNext)
	{
		this.private_AddPrChange();
		AscCommon.History.Add(new CChangesParagraphKeepNext(this, this.Pr.KeepNext, Value));
		this.Pr.KeepNext = Value;

		// Need to recalculate the final style
		this.CompiledPr.NeedRecalc = true;
		this.private_UpdateTrackRevisionOnChangeParaPr(true);
	}
};
Paragraph.prototype.IsKeepNext = function()
{
	return this.Get_CompiledPr2(false).ParaPr.KeepNext;
};
Paragraph.prototype.Set_WidowControl = function(Value)
{
	if (Value != this.Pr.WidowControl)
	{
		this.private_AddPrChange();
		AscCommon.History.Add(new CChangesParagraphWidowControl(this, this.Pr.WidowControl, Value));
		this.Pr.WidowControl = Value;

		// Need to recalculate the final style
		this.CompiledPr.NeedRecalc = true;
		this.private_UpdateTrackRevisionOnChangeParaPr(true);
	}
};
Paragraph.prototype.Set_Borders = function(Borders)
{
	if (undefined === Borders)
		return;

	var OldBorders = this.Get_CompiledPr2(false).ParaPr.Brd;

	if (undefined != Borders.Between)
	{
		var NewBorder = undefined;
		if (undefined != Borders.Between.Value /*&& border_Single === Borders.Between.Value*/)
		{
			NewBorder         = new CDocumentBorder();
			NewBorder.Color   = ( undefined != Borders.Between.Color ? new CDocumentColor(Borders.Between.Color.r, Borders.Between.Color.g, Borders.Between.Color.b) : new CDocumentColor(OldBorders.Between.Color.r, OldBorders.Between.Color.g, OldBorders.Between.Color.b) );
			NewBorder.Space   = ( undefined != Borders.Between.Space ? Borders.Between.Space : OldBorders.Between.Space );
			NewBorder.Size    = ( undefined != Borders.Between.Size ? Borders.Between.Size : OldBorders.Between.Size  );
			NewBorder.Value   = ( undefined != Borders.Between.Value ? Borders.Between.Value : OldBorders.Between.Value );
			NewBorder.Unifill = ( undefined != Borders.Between.Unifill ? Borders.Between.Unifill.createDuplicate() : OldBorders.Between.Unifill );
		}

		this.private_AddPrChange();
		AscCommon.History.Add(new CChangesParagraphBordersBetween(this, this.Pr.Brd.Between, NewBorder));
		this.Pr.Brd.Between = NewBorder;
	}

	if (undefined != Borders.Top)
	{
		var NewBorder = undefined;
		if (undefined != Borders.Top.Value /*&& border_Single === Borders.Top.Value*/)
		{
			NewBorder         = new CDocumentBorder();
			NewBorder.Color   = ( undefined != Borders.Top.Color ? new CDocumentColor(Borders.Top.Color.r, Borders.Top.Color.g, Borders.Top.Color.b) : new CDocumentColor(OldBorders.Top.Color.r, OldBorders.Top.Color.g, OldBorders.Top.Color.b) );
			NewBorder.Space   = ( undefined != Borders.Top.Space ? Borders.Top.Space : OldBorders.Top.Space );
			NewBorder.Size    = ( undefined != Borders.Top.Size ? Borders.Top.Size : OldBorders.Top.Size  );
			NewBorder.Value   = ( undefined != Borders.Top.Value ? Borders.Top.Value : OldBorders.Top.Value );
			NewBorder.Unifill = ( undefined != Borders.Top.Unifill ? Borders.Top.Unifill.createDuplicate() : OldBorders.Top.Unifill );

		}

		this.private_AddPrChange();
		AscCommon.History.Add(new CChangesParagraphBordersTop(this, this.Pr.Brd.Top, NewBorder));
		this.Pr.Brd.Top = NewBorder;
	}

	if (undefined != Borders.Right)
	{
		var NewBorder = undefined;
		if (undefined != Borders.Right.Value /*&& border_Single === Borders.Right.Value*/)
		{
			NewBorder         = new CDocumentBorder();
			NewBorder.Color   = ( undefined != Borders.Right.Color ? new CDocumentColor(Borders.Right.Color.r, Borders.Right.Color.g, Borders.Right.Color.b) : new CDocumentColor(OldBorders.Right.Color.r, OldBorders.Right.Color.g, OldBorders.Right.Color.b) );
			NewBorder.Space   = ( undefined != Borders.Right.Space ? Borders.Right.Space : OldBorders.Right.Space );
			NewBorder.Size    = ( undefined != Borders.Right.Size ? Borders.Right.Size : OldBorders.Right.Size  );
			NewBorder.Value   = ( undefined != Borders.Right.Value ? Borders.Right.Value : OldBorders.Right.Value );
			NewBorder.Unifill = ( undefined != Borders.Right.Unifill ? Borders.Right.Unifill.createDuplicate() : OldBorders.Right.Unifill );

		}

		this.private_AddPrChange();
		AscCommon.History.Add(new CChangesParagraphBordersRight(this, this.Pr.Brd.Right, NewBorder));
		this.Pr.Brd.Right = NewBorder;
	}

	if (undefined != Borders.Bottom)
	{
		var NewBorder = undefined;
		if (undefined != Borders.Bottom.Value /*&& border_Single === Borders.Bottom.Value*/)
		{
			NewBorder         = new CDocumentBorder();
			NewBorder.Color   = ( undefined != Borders.Bottom.Color ? new CDocumentColor(Borders.Bottom.Color.r, Borders.Bottom.Color.g, Borders.Bottom.Color.b) : new CDocumentColor(OldBorders.Bottom.Color.r, OldBorders.Bottom.Color.g, OldBorders.Bottom.Color.b) );
			NewBorder.Space   = ( undefined != Borders.Bottom.Space ? Borders.Bottom.Space : OldBorders.Bottom.Space );
			NewBorder.Size    = ( undefined != Borders.Bottom.Size ? Borders.Bottom.Size : OldBorders.Bottom.Size  );
			NewBorder.Value   = ( undefined != Borders.Bottom.Value ? Borders.Bottom.Value : OldBorders.Bottom.Value );
			NewBorder.Unifill = ( undefined != Borders.Bottom.Unifill ? Borders.Bottom.Unifill.createDuplicate() : OldBorders.Bottom.Unifill );
		}

		this.private_AddPrChange();
		AscCommon.History.Add(new CChangesParagraphBordersBottom(this, this.Pr.Brd.Bottom, NewBorder));
		this.Pr.Brd.Bottom = NewBorder;
	}

	if (undefined != Borders.Left)
	{
		var NewBorder = undefined;
		if (undefined != Borders.Left.Value /*&& border_Single === Borders.Left.Value*/)
		{
			NewBorder         = new CDocumentBorder();
			NewBorder.Color   = ( undefined != Borders.Left.Color ? new CDocumentColor(Borders.Left.Color.r, Borders.Left.Color.g, Borders.Left.Color.b) : new CDocumentColor(OldBorders.Left.Color.r, OldBorders.Left.Color.g, OldBorders.Left.Color.b) );
			NewBorder.Space   = ( undefined != Borders.Left.Space ? Borders.Left.Space : OldBorders.Left.Space );
			NewBorder.Size    = ( undefined != Borders.Left.Size ? Borders.Left.Size : OldBorders.Left.Size  );
			NewBorder.Value   = ( undefined != Borders.Left.Value ? Borders.Left.Value : OldBorders.Left.Value );
			NewBorder.Unifill = ( undefined != Borders.Left.Unifill ? Borders.Left.Unifill.createDuplicate() : OldBorders.Left.Unifill );

		}

		this.private_AddPrChange();
		AscCommon.History.Add(new CChangesParagraphBordersLeft(this, this.Pr.Brd.Left, NewBorder));
		this.Pr.Brd.Left = NewBorder;
	}

	// Need to recalculate the final style
	this.CompiledPr.NeedRecalc = true;
	this.private_UpdateTrackRevisionOnChangeParaPr(true);
};
Paragraph.prototype.Set_Border = function(Border, HistoryType)
{
	switch (HistoryType)
	{
		case AscDFH.historyitem_Paragraph_Borders_Between:
			AscCommon.History.Add(new CChangesParagraphBordersBetween(this, this.Pr.Brd.Between, Border));
			this.Pr.Brd.Between = Border;
			break;
		case AscDFH.historyitem_Paragraph_Borders_Bottom:
			AscCommon.History.Add(new CChangesParagraphBordersBottom(this, this.Pr.Brd.Bottom, Border));
			this.Pr.Brd.Bottom = Border;
			break;
		case AscDFH.historyitem_Paragraph_Borders_Left:
			AscCommon.History.Add(new CChangesParagraphBordersLeft(this, this.Pr.Brd.Left, Border));
			this.Pr.Brd.Left = Border;
			break;
		case AscDFH.historyitem_Paragraph_Borders_Right:
			AscCommon.History.Add(new CChangesParagraphBordersRight(this, this.Pr.Brd.Right, Border));
			this.Pr.Brd.Right = Border;
			break;
		case AscDFH.historyitem_Paragraph_Borders_Top:
			AscCommon.History.Add(new CChangesParagraphBordersTop(this, this.Pr.Brd.Top, Border));
			this.Pr.Brd.Top = Border;
			break;
	}

	this.private_AddPrChange();

	// Need to recalculate the final style
	this.CompiledPr.NeedRecalc = true;
	this.private_UpdateTrackRevisionOnChangeParaPr(true);
};
Paragraph.prototype.Set_Bullet = function(Bullet)
{
	this.private_AddPrChange();
	AscCommon.History.Add(new CChangesParagraphPresentationPrBullet(this, this.Pr.Bullet, Bullet));
	this.Pr.Bullet             = Bullet;
	this.CompiledPr.NeedRecalc = true;
	this.private_UpdateTrackRevisionOnChangeParaPr(true);
};
Paragraph.prototype.SetOutlineLvl = function(nLvl)
{
	if (null === nLvl || -1 === nLvl)
		nLvl = undefined;

	this.private_AddPrChange();
	AscCommon.History.Add(new CChangesParagraphOutlineLvl(this, this.Pr.OutlineLvl, nLvl));
	this.Pr.OutlineLvl = nLvl;
	this.CompiledPr.NeedRecalc = true;
	this.private_UpdateTrackRevisionOnChangeParaPr(true);
};
Paragraph.prototype.GetOutlineLvl = function()
{
	// TODO: The stub with heading styles here is temporary
	var ParaPr  = this.Get_CompiledPr2(false).ParaPr;
	if(this.LogicDocument)
	{
		var oStyles = this.LogicDocument.Get_Styles();
		for (var nIndex = 0; nIndex < 9; ++nIndex)
		{
			if (ParaPr.PStyle === oStyles.Get_Default_Heading(nIndex))
				return nIndex;
		}
	}

	return ParaPr.OutlineLvl;
};
Paragraph.prototype.SetSuppressLineNumbers = function(isSuppress)
{
	if (null === isSuppress)
		isSuppress = undefined;

	this.private_AddPrChange();
	AscCommon.History.Add(new CChangesParagraphSuppressLineNumbers(this, this.Pr.SuppressLineNumbers, isSuppress));
	this.Pr.SuppressLineNumbers = isSuppress;
	this.CompiledPr.NeedRecalc = true;
	this.private_UpdateTrackRevisionOnChangeParaPr(true);
};
Paragraph.prototype.IsSuppressLineNumbers = function()
{
	return this.Get_CompiledPr2(false).ParaPr.SuppressLineNumbers;
};
/**
 * Check whether the current paragraph starts on a new page.
 */
Paragraph.prototype.IsStartFromNewPage = function()
{
	// TODO: For now there is a simple check here. In the future this check will need to be improved.
	//       For example, currently the case when a PageBreak is at the start of the paragraph is not taken into account.

	if ((this.Pages.length > 1 && this.Pages[0].FirstLine === this.Pages[1].FirstLine) || (1 === this.Pages.length && -1 === this.Pages[0].EndLine) || (null === this.Get_DocumentPrev()))
		return true;

	return false;
};
Paragraph.prototype.IsFirstOnDocumentPage = function()
{
	if (!this.IsStartFromNewPage())
		return false;
	
	if (!this.Parent || !this.Parent.IsFirstOnDocumentPage)
		return true;
	
	let curPage = (this.Pages.length > 1 && this.Pages[0].FirstLine === this.Pages[1].FirstLine) ? 1 : 0;
	let relPage = this.GetRelativePage(curPage);
	return this.Parent.IsFirstOnDocumentPage(relPage);
};
/**
 * Return the run that contains this object
 */
Paragraph.prototype.Get_DrawingObjectRun = function(Id)
{
	var Run        = null;
	var ContentLen = this.Content.length;
	for (var Index = 0; Index < ContentLen; Index++)
	{
		var Element = this.Content[Index];

		Run = Element.Get_DrawingObjectRun(Id);

		if (null !== Run)
			return Run;
	}

	return Run;
};
Paragraph.prototype.Get_DrawingObjectContentPos = function(Id)
{
	var ContentPos = new AscWord.CParagraphContentPos();

	var ContentLen = this.Content.length;
	for (var Index = 0; Index < ContentLen; Index++)
	{
		var Element = this.Content[Index];

		if (true === Element.Get_DrawingObjectContentPos(Id, ContentPos, 1))
		{
			ContentPos.Update2(Index, 0);
			return ContentPos;
		}
	}

	return null;
};
Paragraph.prototype.GetRunByElement = function(oRunElement)
{
	for (var nPos = 0, nCount = this.Content.length; nPos < nCount; ++nPos)
	{
		var oResult = this.Content[nPos].GetRunByElement(oRunElement);
		if (oResult)
			return oResult;
	}

	return null;
};
Paragraph.prototype.Internal_CorrectAnchorPos = function(Result, Drawing)
{
	if (!this.IsRecalculated())
		return;

	// Fix the position
	var RelH = Drawing.PositionH.RelativeFrom;
	var RelV = Drawing.PositionV.RelativeFrom;

	if (Asc.c_oAscRelativeFromH.Character != RelH || c_oAscRelativeFromV.Line != RelV)
	{
		var CurLine = Result.Internal.Line;
		if (c_oAscRelativeFromV.Line != RelV)
		{
			var CurPage = Result.Internal.Page;
			CurLine     = this.Pages[CurPage].StartLine;
		}

		Result.X = this.Lines[CurLine].Ranges[0].X - 3.8;
	}

	if (c_oAscRelativeFromV.Line != RelV)
	{
		var CurPage = Result.Internal.Page;
		var CurLine = this.Pages[CurPage].StartLine;
		Result.Y    = this.Pages[CurPage].Y + this.Lines[CurLine].Y - this.Lines[CurLine].Metrics.Ascent;
	}

	if (Asc.c_oAscRelativeFromH.Character === RelH)
	{
		// Do nothing
	}
	else if (c_oAscRelativeFromV.Line === RelV)
	{
		// Do nothing, let the reference stay at the position that is written in NearPos
	}
	else if (0 === Result.Internal.Page)
	{
		// Move the reference to the start of the paragraph
		Result.ContentPos = this.Get_StartPos();
	}
};
/**
 * Get the nearest possible cursor position
 */
Paragraph.prototype.Get_NearestPos = function(CurPage, X, Y, bAnchor, Drawing)
{
	let searchPosXY = this.getSearchPosByXY(X, Y, CurPage, false, false);

	var oState = this.SaveSelectionState();

	this.Set_ParaContentPos(searchPosXY.getPos(), true, searchPosXY.getLine(), searchPosXY.getRange());
	var ContentPos = this.Get_ParaContentPos(false, false);

	ContentPos = this.private_CorrectNearestPos(ContentPos, bAnchor, Drawing);

	var Result = this.Internal_Recalculate_CurPos(false, false, true);

	// Save the paragraph and the found place in the paragraph
	Result.ContentPos = ContentPos;
	Result.SearchPos  = searchPosXY.getPos();
	Result.Paragraph  = this;
	Result.transform  = this.Get_ParentTextTransform();

	if (true === bAnchor && undefined !== Drawing && null !== Drawing)
		this.Internal_CorrectAnchorPos(Result, Drawing);

	this.LoadSelectionState(oState);

	return Result;
};
Paragraph.prototype.private_CorrectNearestPos = function(ContentPos, Anchor, Drawing)
{
	// Do not allow inserting and anchoring any objects to a formula
	if (undefined !== Drawing && null !== Drawing)
	{
		var CurPos = ContentPos.Get(0);
		if (para_Math === this.Content[CurPos].Type)
		{
			if (CurPos > 0)
			{
				CurPos--;

				ContentPos = new AscWord.CParagraphContentPos();
				ContentPos.Update(CurPos, 0);
				this.Content[CurPos].Get_EndPos(false, ContentPos, 1);
				this.Set_ParaContentPos(ContentPos, false, -1, -1);
			}
			else
			{
				CurPos++;

				ContentPos = new AscWord.CParagraphContentPos();
				ContentPos.Update(CurPos, 0);
				this.Content[CurPos].Get_StartPos(ContentPos, 1);
				this.Set_ParaContentPos(ContentPos, false, -1, -1);
			}
		}
		
		// TODO: For now let us make the picture move to the given paragraph. Ideally we should find the nearest
		//  position outside the form or another forbidden element
		let classes = this.GetClassesByPos(ContentPos);
		for (let index = 0; index < classes.length; ++index)
		{
			if (classes[index] instanceof AscWord.CInlineLevelSdt && classes[index].IsForm())
			{
				ContentPos = this.GetStartPos();
				break;
			}
		}
	}
	
	return ContentPos;
};
Paragraph.prototype.Check_NearestPos = function(NearPos)
{
	var ParaNearPos     = new CParagraphNearPos();
	ParaNearPos.NearPos = NearPos;

	var Count = this.NearPosArray.length;
	for (var Index = 0; Index < Count; Index++)
	{
		if (this.NearPosArray[Index].NearPos === NearPos)
			return;
	}

	this.NearPosArray.push(ParaNearPos);
	ParaNearPos.Classes.push(this);

	var CurPos = NearPos.ContentPos.Get(0);
	this.Content[CurPos].Check_NearestPos(ParaNearPos, 1);
};
Paragraph.prototype.Clear_NearestPosArray = function()
{
	var ArrayLen = this.NearPosArray.length;

	for (var Pos = 0; Pos < ArrayLen; Pos++)
	{
		var ParaNearPos = this.NearPosArray[Pos];

		var ArrayLen2 = ParaNearPos.Classes.length;

		// Element 0 is the Paragraph class itself, the array in it is cleared at the end of this function
		for (var Pos2 = 1; Pos2 < ArrayLen2; Pos2++)
		{
			var Class          = ParaNearPos.Classes[Pos2];
			Class.NearPosArray = [];
		}
	}

	this.NearPosArray = [];
};
Paragraph.prototype.Get_ParaNearestPos = function(NearPos)
{
	var ArrayLen = this.NearPosArray.length;

	for (var Pos = 0; Pos < ArrayLen; Pos++)
	{
		var ParaNearPos = this.NearPosArray[Pos];

		if (NearPos === ParaNearPos.NearPos)
			return ParaNearPos;
	}

	return null;
};
Paragraph.prototype.Get_Layout = function(ContentPos, Drawing)
{
	var LinePos = this.Get_ParaPosByContentPos(ContentPos);

	var CurLine  = LinePos.Line;
	var CurRange = LinePos.Range;
	var CurPage  = LinePos.Page;

	if (!this.IsRecalculated())
		return null;

	var X = this.Lines[CurLine].Ranges[CurRange].XVisible;
	var Y = this.Pages[CurPage].Y + this.Lines[CurLine].Y;

	if (true === this.Numbering.checkRange(CurRange, CurLine))
		X += this.Numbering.WidthVisible;

	var DrawingLayout = new CParagraphDrawingLayout(Drawing, this, X, Y, CurLine, CurRange, CurPage);

	var StartPos = this.Lines[CurLine].Ranges[CurRange].StartPos;
	var EndPos   = this.Lines[CurLine].Ranges[CurRange].EndPos;

	var CurContentPos = ContentPos.Get(0);

	for (var CurPos = StartPos; CurPos <= EndPos; CurPos++)
	{
		this.Content[CurPos].Get_Layout(DrawingLayout, ( CurPos === CurContentPos ? true : false ), ContentPos, 1);

		if (true === DrawingLayout.Layout)
		{
			var isInHdrFtr    = this.Parent.IsHdrFtr();
			var LogicDocument = this.LogicDocument;
			var LD_PageLimits = LogicDocument.Get_PageLimits(CurPage);
			var LD_PageFields = LogicDocument.Get_PageFields(CurPage, isInHdrFtr);

			var Page_Width  = LD_PageLimits.XLimit;
			var Page_Height = LD_PageLimits.YLimit;

			var X_Left_Field   = LD_PageFields.X;
			var Y_Top_Field    = LD_PageFields.Y;
			var X_Right_Field  = LD_PageFields.XLimit;
			var Y_Bottom_Field = LD_PageFields.YLimit;

			var X_Left_Margin   = X_Left_Field;
			var X_Right_Margin  = Page_Width - X_Right_Field;
			var Y_Bottom_Margin = Page_Height - Y_Bottom_Field;
			var Y_Top_Margin    = Y_Top_Field;

			var CurPage = DrawingLayout.Page;
			var Drawing = DrawingLayout.Drawing;

			var PageAbs   = this.GetAbsolutePage(CurPage);
			var ColumnAbs = this.GetAbsoluteColumn(CurPage);
			var PageRel   = PageAbs - this.Parent.GetAbsolutePage(0);

			var PageLimits = this.Parent.Get_PageLimits(PageRel);
			var PageFields = this.Parent.Get_PageFields(PageRel, isInHdrFtr);

			var _CurPage = 0;
			if (0 !== PageAbs && CurPage > ColumnAbs)
				_CurPage = CurPage - ColumnAbs;

			var ColumnStartX = (0 === CurPage ? this.X_ColumnStart : this.Pages[_CurPage].X     );
			var ColumnEndX   = (0 === CurPage ? this.X_ColumnEnd : this.Pages[_CurPage].XLimit);

			var Top_Margin    = Y_Top_Margin;
			var Bottom_Margin = Y_Bottom_Margin;
			var Page_H        = Page_Height;

			if (true === this.IsTableCellContent() && undefined != Drawing && true == Drawing.Use_TextWrap())
			{
				Top_Margin    = 0;
				Bottom_Margin = 0;
				Page_H        = 0;
			}

			var PageLimitsOrigin = this.Parent.Get_PageLimits(PageRel);
			if (true === this.IsTableCellContent() && false === Drawing.IsLayoutInCell())
			{
				PageLimitsOrigin     = LogicDocument.Get_PageLimits(PageAbs);
				var PageFieldsOrigin = LogicDocument.Get_PageFields(PageAbs, isInHdrFtr);
				ColumnStartX         = PageFieldsOrigin.X;
				ColumnEndX           = PageFieldsOrigin.XLimit;
			}

			if (undefined != Drawing && true != Drawing.Use_TextWrap())
			{
				PageFields = LD_PageFields;
				PageLimits = LD_PageLimits;
			}

			var ParagraphTop = (true != Drawing.Use_TextWrap() ? this.Lines[this.Pages[_CurPage].StartLine].Top + this.Pages[_CurPage].Y : this.Pages[_CurPage].Y);
			var Layout       = new CParagraphLayout(DrawingLayout.X, DrawingLayout.Y, this.GetAbsolutePage(CurPage), DrawingLayout.LastW, ColumnStartX, ColumnEndX, X_Left_Margin, X_Right_Margin, Page_Width, Top_Margin, Bottom_Margin, Page_H, PageFields.X, PageFields.Y, this.Pages[CurPage].Y + this.Lines[CurLine].Y - this.Lines[CurLine].Metrics.Ascent, ParagraphTop);
			return {ParagraphLayout : Layout, PageLimits : PageLimits, PageLimitsOrigin : PageLimitsOrigin};
		}
	}

	return null;
};
Paragraph.prototype.GetLayout = function(contentPos, useWrap)
{
	let drawing = {
		Use_TextWrap : function()
		{
			return useWrap;
		},
		IsLayoutInCell : function()
		{
			return false;
		}
	};
	
	return this.Get_Layout(contentPos, drawing);
};
Paragraph.prototype.Get_AnchorPos = function(Drawing)
{
	var ContentPos = this.Get_DrawingObjectContentPos(Drawing.Get_Id());

	if (null === ContentPos)
		return {X : 0, Y : 0, Height : 0};

	var ParaPos = this.Get_ParaPosByContentPos(ContentPos);

	// We need not be afraid of changing the cursor position, since this function works only when
	// an autoshape is selected, which means there is no cursor on the screen.

	this.Set_ParaContentPos(ContentPos, false, -1, -1);

	var Result = this.Internal_Recalculate_CurPos(false, false, true);

	Result.Paragraph  = this;
	Result.ContentPos = ContentPos;

	this.Internal_CorrectAnchorPos(Result, Drawing);

	return Result;
};
Paragraph.prototype.IsContentOnFirstPage = function()
{
	// If the paragraph moves to a new page immediately, then this value is usually -1
	if (this.Pages[0].EndLine < 0)
		return false;

	return true;
};
Paragraph.prototype.GetAbsoluteCurrentPage = function()
{
	// Update the position
	this.Internal_Recalculate_CurPos(true, false, false);
	return this.GetAbsolutePage(this.CurPos.PagesPos);
};
Paragraph.prototype.GetRelativeCurrentPage = function()
{
	// Update the position
	this.Internal_Recalculate_CurPos(true, false, false);
	return this.GetRelativePage(this.CurPos.PagesPos);
};
Paragraph.prototype.CollectDocumentStatistics = function(Stats)
{
	var ParaStats = new CParagraphStatistics(Stats);
	var Count     = this.Content.length;

	for (var Index = 0; Index < Count; Index++)
	{
		var Item = this.Content[Index];
		Item.CollectDocumentStatistics(ParaStats);
	}

	this.CollectNumberingStatistics(ParaStats);

	if (false === ParaStats.EmptyParagraph)
		Stats.Add_Paragraph();
};
/**
 * Counts the list number of the paragraph, if it has one
 * @param {CParagraphStatistics} ParaStats
 */
Paragraph.prototype.CollectNumberingStatistics = function(ParaStats)
{
	var oNumPr = this.GetNumPr();
	if (!oNumPr)
		return;

	ParaStats.EmptyParagraph = false;

	var oNum = this.Parent.GetNumbering().GetNum(oNumPr.NumId);
	if (oNum)
		oNum.GetLvl(oNumPr.Lvl).CollectDocumentStatistics(ParaStats.Stats);
};
Paragraph.prototype.Get_ParentTextTransform = function()
{
	if (this.Parent)
		return this.Parent.Get_ParentTextTransform();

	return null;
};
Paragraph.prototype.Get_ParentTextInvertTransform = function()
{
	var CurDocContent = this.Parent;
	var oCell;
	while (oCell = CurDocContent.IsTableCellContent(true))
	{
		CurDocContent = oCell.Row.Table.Parent;
	}
	if (CurDocContent.Parent)
	{
		if (CurDocContent.Parent.invertTransformText)
		{
			return CurDocContent.Parent.invertTransformText;
		}
		if (CurDocContent.Parent.parent && CurDocContent.Parent.parent.invertTransformText)
		{
			return CurDocContent.Parent.parent.invertTransformText;
		}
	}
	if (CurDocContent.invertTransformText)
	{
		return CurDocContent.invertTransformText;
	}
	return null;
};
Paragraph.prototype.UpdateCursorType = function(X, Y, CurPage)
{
	let logicDocument   = this.GetLogicDocument();
	let drawingDocument = this.getDrawingDocument();
	if (!this.IsRecalculated() || !drawingDocument)
		return;
	
	CurPage            = Math.max(0, Math.min(CurPage, this.Pages.length - 1));
	var text_transform = this.Get_ParentTextTransform();
	var MMData         = new AscCommon.CMouseMoveData();
	var Coords         = drawingDocument.ConvertCoordsToCursorWR(X, Y, this.GetAbsolutePage(CurPage), text_transform);
	MMData.X_abs       = Coords.X;
	MMData.Y_abs       = Coords.Y;

	// TODO: The search for hyperlinks and footnotes needs to be redone through SelectedElementsInfo
	var oInfo = new CSelectedElementsInfo();

	var oContentPos = this.getSearchPosByXY(X, Y, CurPage, false, false).getPos();
	this.GetSelectedElementsInfo(oInfo, oContentPos, 0);

	var bPageRefLink = false;
	var arrComplexFields = this.GetComplexFieldsByPos(oContentPos);
	for (var nIndex = 0, nCount = arrComplexFields.length; nIndex < nCount; ++nIndex)
	{
		var oComplexField = arrComplexFields[nIndex];
		var oInstruction  = oComplexField.GetInstruction();
		if (oInstruction && AscWord.fieldtype_PAGEREF === oInstruction.GetType() && oInstruction.IsHyperlink())
		{
			bPageRefLink = true;
			break;
		}
	}

	var isInText   = this.IsInText(X, Y, CurPage);
	var isCheckBox = false;

	var oContentControl = oInfo.GetInlineLevelSdt();
	var oHyperlink      = oInfo.GetHyperlink();
	if (oContentControl)
	{
		oContentControl.DrawContentControlsTrack(AscCommon.ContentControlTrack.Hover, X, Y, CurPage);
		isCheckBox = (oContentControl.CheckHitInContentControlByXY(X, Y, this.GetAbsolutePage(CurPage), false)
			&& (oContentControl.IsCheckBox() || (logicDocument && oContentControl.IsLabeledCheckBox() && logicDocument.IsFillingOFormMode())));
	}

	var Footnote      = this.CheckFootnote(X, Y, CurPage);
	var oReviewChange = null;

	if (isInText && null != oHyperlink && (Y <= this.Pages[CurPage].Bounds.Bottom && Y >= this.Pages[CurPage].Bounds.Top))
	{
		MMData.Type      = Asc.c_oAscMouseMoveDataTypes.Hyperlink;
		MMData.Hyperlink = new Asc.CHyperlinkProperty(oHyperlink);

		MMData.Hyperlink.ToolTip = oHyperlink.GetToolTip();
	}
	else if (isInText && null !== Footnote && this.Parent.GetTopDocumentContent() instanceof CDocument)
	{
		MMData.Type   = Asc.c_oAscMouseMoveDataTypes.Footnote;
		MMData.Text   = Footnote.GetHint();
		MMData.Number = Footnote.GetNumber();
	}
	else if ((oReviewChange = this.private_GetReviewChangeForHover(X, Y, CurPage, oContentPos, isInText)))
	{
		MMData.Type         = Asc.c_oAscMouseMoveDataTypes.Review;
		MMData.ReviewChange = oReviewChange;
	}
	else
	{
		MMData.Type = Asc.c_oAscMouseMoveDataTypes.Common;
	}

	if (isInText && (isCheckBox || ((null != oHyperlink || bPageRefLink) && true === AscCommon.global_keyboardEvent.CtrlKey)))
		drawingDocument.SetCursorType("pointer", MMData);
	else if (this.LogicDocument && this.LogicDocument.IsDocumentEditor() && this.LogicDocument.IsFillingOFormMode())
		drawingDocument.SetCursorType("default", MMData);
	else if (IsVerticalTextTransform(this.Get_ParentTextTransform()))
		drawingDocument.SetCursorType("vertical-text", MMData);
	else
		drawingDocument.SetCursorType("text", MMData);

	var Bounds = this.Pages[CurPage].Bounds;
	if (true === this.Lock.Is_Locked() && X < Bounds.Right && X > Bounds.Left && Y > Bounds.Top && Y < Bounds.Bottom && this.LogicDocument && !this.LogicDocument.IsViewModeInReview())
	{
		var _X = this.Pages[CurPage].X;
		var _Y = this.Pages[CurPage].Y;

		var MMData              = new AscCommon.CMouseMoveData();
		var Coords              = drawingDocument.ConvertCoordsToCursorWR(_X, _Y, this.GetAbsolutePage(CurPage), text_transform);
		MMData.X_abs            = Coords.X - 5;
		MMData.Y_abs            = Coords.Y;
		MMData.Type             = Asc.c_oAscMouseMoveDataTypes.LockedObject;
		MMData.UserId           = this.Lock.Get_UserId();
		MMData.HaveChanges      = this.Lock.Have_Changes();
		MMData.LockedObjectType = c_oAscMouseMoveLockedObjectType.Common;

		editor.sync_MouseMoveCallback(MMData);
	}
};
Paragraph.prototype.Document_CreateFontMap = function(FontMap)
{
	if (true === this.FontMap.NeedRecalc)
	{
		this.FontMap.Map = {};

		this.private_CompileParaPr();

		var FontScheme = this.Get_Theme().themeElements.fontScheme;
		var CurTextPr  = this.CompiledPr.Pr.TextPr.Copy();

		CurTextPr.Document_CreateFontMap(this.FontMap.Map, FontScheme);

		CurTextPr.Merge(this.TextPr.Value);
		CurTextPr.Document_CreateFontMap(this.FontMap.Map, FontScheme);

		var Count = this.Content.length;
		for (var Index = 0; Index < Count; Index++)
		{
			this.Content[Index].Create_FontMap(this.FontMap.Map);
		}

		this.FontMap.NeedRecalc = false;
	}

	for (var Key in this.FontMap.Map)
	{
		FontMap[Key] = this.FontMap.Map[Key];
	}
};
Paragraph.prototype.Document_CreateFontCharMap = function(FontCharMap)
{
	// TODO: This function is obsolete and is not used
};
Paragraph.prototype.Document_Get_AllFontNames = function(AllFonts)
{
	// Look at the paragraph end mark
	this.TextPr.Value.Document_Get_AllFontNames(AllFonts);
	if(this.Pr.Bullet)
	{
		this.Pr.Bullet.Get_AllFontNames(AllFonts);
	}
	if(this.Pr.DefaultRunPr)
	{
        this.Pr.DefaultRunPr.Document_Get_AllFontNames(AllFonts);
	}

	var Count = this.Content.length;
	for (var Index = 0; Index < Count; Index++)
	{
		this.Content[Index].Get_AllFontNames(AllFonts);
	}
};
/**
 * Update the ruler
 */
Paragraph.prototype.Document_UpdateRulersState = function()
{
	if (this.IsRecalculated() && this.CalculatedFrame)
	{
		var oFrame = this.CalculatedFrame;
		this.Parent.DrawingDocument.Set_RulerState_Paragraph({
			L         : oFrame.L2,
			T         : oFrame.T2,
			R         : oFrame.L2 + oFrame.W2,
			B         : oFrame.T2 + oFrame.H2,
			PageIndex : this.GetAbsoluteStartPage(),
			Frame     : this
		}, false);
	}
	else if (this.Parent instanceof CDocument && this.LogicDocument)
	{
		this.LogicDocument.Document_UpdateRulersStateBySection();
	}
};
/**
 * For now here we only check whether we are inside a hyperlink
 */
Paragraph.prototype.Document_UpdateInterfaceState = function()
{
	var StartPos, EndPos;
	if (true === this.Selection.Use)
	{
		StartPos = this.Get_ParaContentPos(true, true);
		EndPos   = this.Get_ParaContentPos(true, false);
	}
	else
	{
		var CurPos = this.Get_ParaContentPos(false, false);
		StartPos   = CurPos;
		EndPos     = CurPos;
	}

	if (this.IsSpellingUse() && (selectionflag_Numbering !== this.Selection.Flag && selectionflag_NumberingCur !== this.Selection.Flag))
	{
		let oSpellCheckElement = this.SpellChecker.GetElementByRange(StartPos, EndPos);
		if (oSpellCheckElement && oSpellCheckElement.IsWrong())
		{
			this.SpellChecker.CheckVariants(oSpellCheckElement);
			editor.sync_SpellCheckCallback(oSpellCheckElement.GetWord(), false, oSpellCheckElement.GetVariants(), this.GetId(), oSpellCheckElement);
		}
	}

	if (true === this.Selection.Use)
	{
		var StartPos = this.Selection.StartPos;
		var EndPos   = this.Selection.EndPos;
		if (StartPos > EndPos)
		{
			StartPos = this.Selection.EndPos;
			EndPos   = this.Selection.StartPos;
		}

		for (var CurPos = StartPos; CurPos <= EndPos; CurPos++)
		{
			var Element = this.Content[CurPos];

			if (true !== Element.IsSelectionEmpty() && Element.Document_UpdateInterfaceState)
				Element.Document_UpdateInterfaceState();
		}
	}
	else
	{
		var CurType = this.Content[this.CurPos.ContentPos].Type;
		if (this.Content[this.CurPos.ContentPos].Document_UpdateInterfaceState)
			this.Content[this.CurPos.ContentPos].Document_UpdateInterfaceState();
	}

	var arrComplexFields = this.GetCurrentComplexFields();
	for (var nIndex = 0, nCount = arrComplexFields.length; nIndex < nCount; ++nIndex)
	{
		var oInstruction = arrComplexFields[nIndex].GetInstruction();
		if (oInstruction && AscWord.fieldtype_HYPERLINK === oInstruction.GetType())
		{
			var oHyperProps = new Asc.CHyperlinkProperty();
			oHyperProps.put_ToolTip(oInstruction.GetToolTip());
			oHyperProps.put_Value(oInstruction.GetValue());
			oHyperProps.put_Text(this.LogicDocument ? this.LogicDocument.GetComplexFieldTextValue(arrComplexFields[nIndex]) : null);
			oHyperProps.put_InternalHyperlink(oInstruction);
			editor.sync_HyperlinkPropCallback(oHyperProps);
		}
	}
};
Paragraph.prototype.private_GetReviewChangesByContentPos = function(oContentPos)
{
	var arrResultChanges = [];
	if (!this.LogicDocument || !oContentPos)
		return;

	var oTrackManager = this.LogicDocument.GetTrackRevisionsManager();

	var arrChanges = oTrackManager.GetElementChanges(this.GetId());
	if (arrChanges.length > 0)
	{
		for (var nChangeIndex = 0, nChangesCount = arrChanges.length; nChangeIndex < nChangesCount; ++nChangeIndex)
		{
			var oChange     = arrChanges[nChangeIndex];
			var nChangeType = oChange.get_Type();
			if ((c_oAscRevisionsChangeType.TextAdd !== nChangeType
				&& c_oAscRevisionsChangeType.TextRem !== nChangeType
				&& c_oAscRevisionsChangeType.TextPr !== nChangeType)
				|| (oContentPos.Compare(oChange.get_StartPos()) >= 0
					&& oContentPos.Compare(oChange.get_EndPos()) <= 0))
			{
				arrResultChanges.push(oChange);
			}
		}
	}

	return arrResultChanges;
};
Paragraph.prototype.private_GetReviewChangeForHover = function(X, Y, CurPage, oContentPos, isInText)
{
	if (this.Pages.length <= CurPage)
		return null;

	var oLogicDocument = this.LogicDocument;
	if (!oLogicDocument || !oLogicDocument.IsDocumentEditor() || oLogicDocument.IsSimpleMarkupInReview())
		return null;

	var oTrackManager = oLogicDocument.GetTrackRevisionsManager();
	var oCurChange    = oTrackManager.GetCurrentChange();
	if (isInText
		&& oCurChange
		&& oCurChange.CheckHitByParagraphContentPos(this, oContentPos))
	{
		return oCurChange;
	}

	var arrChanges = this.private_GetReviewChangesByContentPos(oContentPos);
	var oChange    = null;

	for (var nIndex = 0, nChangesCount = arrChanges.length; nIndex < nChangesCount; ++nIndex)
	{
		var oCurChange = arrChanges[nIndex];
		var nType      = oCurChange.get_Type();
		if (isInText && (Asc.c_oAscRevisionsChangeType.ParaAdd === nType || Asc.c_oAscRevisionsChangeType.ParaRem === nType))
		{
			if (this.CheckHitInParaEnd(X, Y, CurPage))
				return oCurChange;
		}
		else if (Asc.c_oAscRevisionsChangeType.ParaPr === nType)
		{
			var oPr   = this.Get_CompiledPr2(false);
			var X_min = -3 + Math.min(this.Pages[CurPage].X, this.Pages[CurPage].X + oPr.ParaPr.Ind.Left, this.Pages[CurPage].X + oPr.ParaPr.Ind.Left + oPr.ParaPr.Ind.FirstLine);
			var Y_top = this.Pages[CurPage].Bounds.Top;
			var Y_bot = this.Pages[CurPage].Bounds.Bottom;

			if (Math.abs(X - X_min) < 2 && Y > Y_top - 2 && Y < Y_bot + 2)
				return oCurChange;
		}
		else if (isInText && Asc.c_oAscRevisionsChangeType.TextPr === nType)
		{
			if (!oChange || oChange.GetWeight() < oCurChange.GetWeight())
				oChange = oCurChange;
		}
		else if (isInText && (Asc.c_oAscRevisionsChangeType.TextAdd === nType || Asc.c_oAscRevisionsChangeType.TextRem === nType))
		{
			if (!oChange || oChange.GetWeight() < oCurChange.GetWeight())
				oChange = oCurChange;
		}

	}

	return oChange;
};
Paragraph.prototype.CollectSelectedReviewChanges = function(oTrackManager)
{
	var oLogicDocument = this.GetLogicDocument();
	if (!this.IsRecalculated() || !oLogicDocument)
		return;

	var isSelection = this.IsSelectionUse();

	var oStartPos, oEndPos;
	if (isSelection)
	{
		oStartPos = this.Get_ParaContentPos(true, true);
		oEndPos   = this.Get_ParaContentPos(true, false);

		if (oStartPos.Compare(oEndPos) > 0)
		{
			var oTemp = oStartPos;
			oStartPos = oEndPos;
			oEndPos   = oTemp;
		}
	}
	else
	{
		oStartPos = this.Get_ParaContentPos(false, false);
		oEndPos   = oStartPos;
	}

	var nX       = 0;
	var nY       = 0;
	var nPageAbs = 0;

	var oParaPos = this.Get_ParaPosByContentPos(oStartPos);
	if (this.Pages.length > oParaPos.Page && this.Lines.length > oParaPos.Line)
	{
		nPageAbs = this.GetAbsolutePage(oParaPos.Page);
		nY       = this.Pages[oParaPos.Page].Y + this.Lines[oParaPos.Line].Top;
		nX       = oLogicDocument.Get_PageLimits(nPageAbs).XLimit;
	}

	var arrChanges = oTrackManager.GetElementChanges(this.GetId());
	for (var nChangeIndex = 0, nChangesCount = arrChanges.length; nChangeIndex < nChangesCount; ++nChangeIndex)
	{
		var oChange = arrChanges[nChangeIndex];

		if ((oChange.IsParaPrChange() && (!isSelection || this.IsSelectedAll()))
			|| (oChange.IsParagraphContentChange() && (!isSelection || this.IsSelectionToEnd()))
			|| (oChange.IsTextChange()
				&& oStartPos.Compare(oChange.GetEndPos()) <= 0
				&& oEndPos.Compare(oChange.GetStartPos()) >= 0))
		{
			oChange.SetInternalPos(nX, nY, nPageAbs);
			oTrackManager.AddSelectedChange(oChange);
		}
	}
};
/**
 * A function that must be called before deleting this element
 */
Paragraph.prototype.PreDelete = function()
{
	if (this.isPreventedPreDelete())
		return;
	
	// Since this element is being deleted, all records about
	// inline objects in the parent class that are used in this paragraph must be deleted.
	// In addition, if comments started or ended here, they are also
	// deleted.

	let logicDocument = this.GetLogicDocument();
	for (var Index = 0; Index < this.Content.length; Index++)
	{
		var Item = this.Content[Index];

		if (Item.PreDelete)
			Item.PreDelete(true);
		
		if (logicDocument && logicDocument.IsDocumentEditor())
		{
			if (para_Comment === Item.Type && true === logicDocument.RemoveCommentsOnPreDelete)
				logicDocument.RemoveComment(Item.CommentId, true, false);
			else if (para_Bookmark === Item.Type)
				logicDocument.GetBookmarksManager().SetNeedUpdate(true);
		}
	}

	this.RemoveSelection();

	this.UpdateDocumentOutline();
	this.private_RefreshNumbering();

	if (undefined !== this.Get_SectionPr() && this.LogicDocument)
	{
		// So that when deleting a paragraph with a section, the section recalculation is started correctly, and
		// it is recalculated correctly on Undo/Redo.
		this.Set_SectionPr(undefined);
	}
};
//----------------------------------------------------------------------------------------------------------------------
// Additional functions
//----------------------------------------------------------------------------------------------------------------------
Paragraph.prototype.Document_SetThisElementCurrent = function(bUpdateStates)
{
	let parent = this.GetParent();
	if (!parent)
		return;
	
	parent.Update_ContentIndexing();
	parent.Set_CurrentElement(this.Index, bUpdateStates);
};
Paragraph.prototype.IsThisElementCurrent = function()
{
	let parent = this.GetParent();
	if (!parent)
		return false;
	
	let nIndex = this.GetIndex();
	if (-1 === nIndex || docpostype_Content !== parent.GetDocPosType())
		return false;
	
	if ((parent.IsSelectionUse()
			&& (parent.Selection.StartPos !== parent.Selection.EndPos
				|| nIndex !== parent.Selection.StartPos))
		|| (!parent.IsSelectionUse() && nIndex !== parent.CurPos.ContentPos))
		return false;

	return parent.IsThisElementCurrent();
};
Paragraph.prototype.Is_Inline = function()
{
	if(this.bFromDocument === false)
	{
		return true;
	}
	// An empty element with a section break is considered an Inline paragraph.
	var PrevElement = this.Get_DocumentPrev();
	if (true === this.Is_Empty() && undefined !== this.Get_SectionPr() && null !== PrevElement && (type_Paragraph !== PrevElement.Get_Type() || undefined === PrevElement.Get_SectionPr()))
		return true;

	if (undefined === this.Parent || (!(this.Parent instanceof CDocument) && (undefined === this.Parent.Parent || !(this.Parent.Parent instanceof CHeaderFooter))))
		return true;

	var oFramePr = this.Get_FramePr();
	if (oFramePr && !oFramePr.IsInline())
		return false;

	return true;
};
Paragraph.prototype.IsInline = function()
{
	return this.Is_Inline();
};
Paragraph.prototype.IsLastEmptyParaAfterTableInTableCell = function()
{

};
Paragraph.prototype.GetFramePr = function()
{
	return this.Get_CompiledPr2(false).ParaPr.FramePr;
};
Paragraph.prototype.Get_FramePr = function()
{
	return this.GetFramePr();
};
Paragraph.prototype.Set_FramePr = function(FramePr, bDelete)
{
	var FramePr_old = this.Pr.FramePr;
	if (undefined === bDelete)
		bDelete = false;

	if (true === bDelete)
	{
		this.Pr.FramePr = undefined;
		this.private_AddPrChange();
		AscCommon.History.Add(new CChangesParagraphFramePr(this, FramePr_old, undefined));
		this.CompiledPr.NeedRecalc = true;
		this.private_UpdateTrackRevisionOnChangeParaPr(true);
		return;
	}

	var FrameParas = this.Internal_Get_FrameParagraphs();

	// Here FramePr is an object of the asc_CParagraphFrame class from api.js
	if (true === FramePr.FromDropCapMenu && 1 === FrameParas.length)
	{
		// Here we look only at the number of lines, the font, the type and the horizontal indent from the text
		var NewFramePr = FramePr_old ? FramePr_old.Copy() : new CFramePr();

		if (undefined != FramePr.DropCap)
		{
			var OldLines = NewFramePr.Lines;
			NewFramePr.Init_Default_DropCap(FramePr.DropCap === Asc.c_oAscDropCap.Drop ? true : false);
			NewFramePr.Lines = OldLines;
		}

		if (undefined != FramePr.Lines)
		{
			var AnchorPara = this.Get_FrameAnchorPara();

			if (null === AnchorPara || AnchorPara.Lines.length <= 0)
				return;

			var Before = AnchorPara.Get_CompiledPr().ParaPr.Spacing.Before;
			var LineH  = AnchorPara.Lines[0].Bottom - AnchorPara.Lines[0].Top - Before;
			var LineTA = AnchorPara.Lines[0].Metrics.TextAscent2;
			var LineTD = AnchorPara.Lines[0].Metrics.TextDescent + AnchorPara.Lines[0].Metrics.LineGap;

			this.Set_Spacing({LineRule : linerule_Exact, Line : FramePr.Lines * LineH}, false);
			this.Update_DropCapByLines(this.Internal_CalculateTextPr(this.Internal_GetStartPos()), FramePr.Lines, LineH, LineTA, LineTD, Before);

			NewFramePr.Lines = FramePr.Lines;
		}

		if (undefined != FramePr.FontFamily)
		{
			var FF = new ParaTextPr({RFonts : {Ascii : {Name : FramePr.FontFamily.Name, Index : -1}}});
			this.SelectAll();
			this.Add(FF);
			this.RemoveSelection();
		}

		if (undefined != FramePr.HSpace)
			NewFramePr.HSpace = FramePr.HSpace;

		this.Pr.FramePr = NewFramePr;
	}
	else
	{
		var NewFramePr = FramePr_old ? FramePr_old.Copy() : new CFramePr();

		if (undefined != FramePr.H)
			NewFramePr.H = FramePr.H;

		if (undefined != FramePr.HAnchor)
			NewFramePr.HAnchor = FramePr.HAnchor;

		if (undefined != FramePr.HRule)
			NewFramePr.HRule = FramePr.HRule;

		if (undefined != FramePr.HSpace)
			NewFramePr.HSpace = FramePr.HSpace;

		if (undefined != FramePr.Lines)
			NewFramePr.Lines = FramePr.Lines;

		if (undefined != FramePr.VAnchor)
			NewFramePr.VAnchor = FramePr.VAnchor;

		if (undefined != FramePr.VSpace)
			NewFramePr.VSpace = FramePr.VSpace;

		// Because undefined is a normal value (and W is always filled in in the interface)
		NewFramePr.W = FramePr.W;

		if (undefined != FramePr.X)
		{
			NewFramePr.X      = FramePr.X;
			NewFramePr.XAlign = undefined;
		}

		if (undefined != FramePr.XAlign)
		{
			NewFramePr.XAlign = FramePr.XAlign;
			NewFramePr.X      = undefined;
		}

		if (undefined != FramePr.Y)
		{
			NewFramePr.Y      = FramePr.Y;
			NewFramePr.YAlign = undefined;
		}

		if (undefined != FramePr.YAlign)
		{
			NewFramePr.YAlign = FramePr.YAlign;
			NewFramePr.Y      = undefined;
		}

		if (undefined !== FramePr.Wrap)
		{
			if (false === FramePr.Wrap)
				NewFramePr.Wrap = wrap_NotBeside;
			else if (true === FramePr.Wrap)
				NewFramePr.Wrap = wrap_Around;
			else
				NewFramePr.Wrap = FramePr.Wrap;
		}

		this.Pr.FramePr = NewFramePr;
	}

	if (undefined != FramePr.Brd)
	{
		var Count = FrameParas.length;
		for (var Index = 0; Index < Count; Index++)
		{
			FrameParas[Index].Set_Borders(FramePr.Brd);
		}
	}

	if (FramePr.Shd)
	{
		var Count = FrameParas.length;
		for (var Index = 0; Index < Count; Index++)
		{
			FrameParas[Index].Set_Shd(FramePr.Shd);
		}
	}

	this.private_AddPrChange();
	AscCommon.History.Add(new CChangesParagraphFramePr(this, FramePr_old, this.Pr.FramePr));
	this.CompiledPr.NeedRecalc = true;
	this.private_UpdateTrackRevisionOnChangeParaPr(true);
};
Paragraph.prototype.Set_FramePr2 = function(FramePr)
{
	this.private_AddPrChange();
	AscCommon.History.Add(new CChangesParagraphFramePr(this, this.Pr.FramePr, FramePr));
	this.Pr.FramePr            = FramePr;
	this.CompiledPr.NeedRecalc = true;
	this.private_UpdateTrackRevisionOnChangeParaPr(true);
};
Paragraph.prototype.Set_FrameParaPr = function(Para)
{
	Para.CopyPr(this);
	Para.Set_Ind({FirstLine : 0}, false);
	this.Set_Spacing({After : 0}, false);
	this.Set_Ind({Right : 0}, false);
	this.RemoveNumPr();
};
Paragraph.prototype.Get_FrameBounds = function(FrameX, FrameY, FrameW, FrameH)
{
	var X0 = FrameX, Y0 = FrameY, X1 = FrameX + FrameW, Y1 = FrameY + FrameH;

	var Paras   = this.Internal_Get_FrameParagraphs();
	var Count   = Paras.length;
	var FramePr = this.Get_FramePr();

	if (0 >= Count)
		return {X : X0, Y : Y0, W : X1 - X0, H : Y1 - Y0};

	for (var Index = 0; Index < Count; Index++)
	{
		var Para   = Paras[Index];
		var ParaPr = Para.Get_CompiledPr2(false).ParaPr;
		var Brd    = ParaPr.Brd;

		var _X0 = FrameX;

		if (undefined !== Brd.Left && border_None !== Brd.Left.Value)
			_X0 -= Brd.Left.Size + Brd.Left.Space + 1;

		if (_X0 < X0)
			X0 = _X0;

		var _X1 = FrameX + FrameW;

		if (undefined !== Brd.Right && border_None !== Brd.Right.Value)
		{
			_X1 = Math.max(_X1, _X1 - ParaPr.Ind.Right);
			_X1 += Brd.Right.Size + Brd.Right.Space + 1;
		}

		if (_X1 > X1)
			X1 = _X1;
	}

	var _Y1          = Y1;
	var BottomBorder = Paras[Count - 1].Get_CompiledPr2(false).ParaPr.Brd.Bottom;
	if (undefined !== BottomBorder && border_None !== BottomBorder.Value)
		_Y1 += BottomBorder.Size + BottomBorder.Space;

	if (_Y1 > Y1 && ( Asc.linerule_Auto === FramePr.HRule || ( Asc.linerule_AtLeast === FramePr.HRule && FrameH >= FramePr.H ) ))
		Y1 = _Y1;

	return {X : X0, Y : Y0, W : X1 - X0, H : Y1 - Y0};
};
Paragraph.prototype.SetCalculatedFrame = function(oFrame)
{
	this.CalculatedFrame = oFrame;
	oFrame.AddParagraph(this);
};
Paragraph.prototype.GetCalculatedFrame = function()
{
	return this.CalculatedFrame;
};
Paragraph.prototype.Internal_Get_FrameParagraphs = function()
{
	if (this.CalculatedFrame && this.CalculatedFrame.GetParagraphs().length > 0)
		return this.CalculatedFrame.GetParagraphs();

	var FrameParas = [];

	var FramePr = this.Get_FramePr();
	if (undefined === FramePr)
		return FrameParas;

	FrameParas.push(this);

	var Prev = this.Get_DocumentPrev();
	while (null != Prev)
	{
		if (type_Paragraph === Prev.GetType())
		{
			var PrevFramePr = Prev.Get_FramePr();
			if (undefined != PrevFramePr && true === FramePr.Compare(PrevFramePr))
			{
				FrameParas.push(Prev);
				Prev = Prev.Get_DocumentPrev();
			}
			else
				break;
		}
		else
			break;
	}

	var Next = this.Get_DocumentNext();
	while (null != Next)
	{
		if (type_Paragraph === Next.GetType())
		{
			var NextFramePr = Next.Get_FramePr();
			if (undefined != NextFramePr && true === FramePr.Compare(NextFramePr))
			{
				FrameParas.push(Next);
				Next = Next.Get_DocumentNext();
			}
			else
				break;
		}
		else
			break;
	}

	return FrameParas;
};
Paragraph.prototype.Is_LineDropCap = function()
{
	var FrameParas = this.Internal_Get_FrameParagraphs();
	if (1 !== FrameParas.length || 1 !== this.Lines.length)
		return false;

	return true;
};
Paragraph.prototype.Get_LineDropCapWidth = function()
{
	var W      = this.Lines[0].Ranges[0].W;
	var ParaPr = this.Get_CompiledPr2(false).ParaPr;
	W += ParaPr.Ind.Left + ParaPr.Ind.FirstLine;

	return W;
};
Paragraph.prototype.Change_Frame = function(X, Y, W, H, PageIndex)
{
	if (!this.LogicDocument || !this.CalculatedFrame || !this.CalculatedFrame.GetFramePr())
		return;

	var FramePr = this.CalculatedFrame.GetFramePr();

	if (Math.abs(Y - this.CalculatedFrame.T2) < 0.001
		&& Math.abs(X - this.CalculatedFrame.L2) < 0.001
		&& Math.abs(W - this.CalculatedFrame.W2) < 0.001
		&& Math.abs(H - this.CalculatedFrame.H2) < 0.001
		&& PageIndex === this.CalculatedFrame.PageIndex)
		return;

	var FrameParas = this.Internal_Get_FrameParagraphs();
	if (false === this.LogicDocument.Document_Is_SelectionLocked(AscCommon.changestype_None, {
			Type      : AscCommon.changestype_2_ElementsArray_and_Type,
			Elements  : FrameParas,
			CheckType : AscCommon.changestype_Paragraph_Content
		}))
	{
		this.LogicDocument.StartAction(AscDFH.historydescription_Document_ParagraphChangeFrame);
		var NewFramePr = FramePr.Copy();

		if (Math.abs(X - this.CalculatedFrame.L2) > 0.001)
		{
			NewFramePr.X       = X + (this.CalculatedFrame.L - this.CalculatedFrame.L2);
			NewFramePr.XAlign  = undefined;
			NewFramePr.HAnchor = Asc.c_oAscHAnchor.Page;
		}

		if (Math.abs(Y - this.CalculatedFrame.T2) > 0.001)
		{
			NewFramePr.Y       = Y + (this.CalculatedFrame.T - this.CalculatedFrame.T2);
			NewFramePr.YAlign  = undefined;
			NewFramePr.VAnchor = Asc.c_oAscVAnchor.Page;
		}

		if (Math.abs(W - this.CalculatedFrame.W2) > 0.001)
		{
			NewFramePr.W = W - Math.abs(this.CalculatedFrame.W2 - this.CalculatedFrame.W);
		}

		if (Math.abs(H - this.CalculatedFrame.H2) > 0.001)
		{
			if (undefined != FramePr.DropCap && Asc.c_oAscDropCap.None != FramePr.DropCap && 1 === FrameParas.length)
			{
				var PageH        = this.LogicDocument.Get_PageLimits(PageIndex).YLimit;
				var _H           = Math.min(H, PageH);
				NewFramePr.Lines = this.Update_DropCapByHeight(_H);
				NewFramePr.HRule = linerule_Exact;
				NewFramePr.H     = H - Math.abs(this.CalculatedFrame.H2 - this.CalculatedFrame.H);
			}
			else
			{
				if (H <= this.CalculatedFrame.H2)
					NewFramePr.HRule = linerule_Exact;
				else
					NewFramePr.HRule = Asc.linerule_AtLeast;

				NewFramePr.H = H;
			}
		}

		var Count = FrameParas.length;
		for (var Index = 0; Index < Count; Index++)
		{
			var Para = FrameParas[Index];
			Para.Set_FramePr(NewFramePr, false);
		}

		this.LogicDocument.Recalculate();
		this.LogicDocument.UpdateInterface();
		this.LogicDocument.UpdateRulers();
		this.LogicDocument.UpdateTracks();
		this.LogicDocument.FinalizeAction();
	}
};
Paragraph.prototype.Supplement_FramePr = function(FramePr)
{
	if (undefined != FramePr.DropCap && Asc.c_oAscDropCap.None != FramePr.DropCap)
	{
		var _FramePr       = this.Get_FramePr();
		var FirstFramePara = this;
		var Prev           = FirstFramePara.Get_DocumentPrev();
		while (null != Prev)
		{
			if (type_Paragraph === Prev.GetType())
			{
				var PrevFramePr = Prev.Get_FramePr();
				if (undefined != PrevFramePr && true === _FramePr.Compare(PrevFramePr))
				{
					FirstFramePara = Prev;
					Prev           = Prev.Get_DocumentPrev();
				}
				else
					break;
			}
			else
				break;
		}

		var TextPr = FirstFramePara.GetFirstRunPr();
		TextPr.ReplaceThemeFonts(this.GetTheme().themeElements.fontScheme);

		if (undefined === TextPr.RFonts || undefined === TextPr.RFonts.Ascii)
		{
			TextPr = this.Get_CompiledPr2(false).TextPr;
			TextPr.ReplaceThemeFonts(this.GetTheme().themeElements.fontScheme);
		}

		FramePr.FontFamily = {
			Name  : TextPr.RFonts.Ascii.Name,
			Index : TextPr.RFonts.Ascii.Index
		};
	}

	var FrameParas = this.Internal_Get_FrameParagraphs();
	var Count      = FrameParas.length;

	var ParaPr = FrameParas[0].Get_CompiledPr2(false).ParaPr.Copy();
	for (var Index = 1; Index < Count; Index++)
	{
		var TempPr = FrameParas[Index].Get_CompiledPr2(false).ParaPr;
		ParaPr     = ParaPr.Compare(TempPr);
	}

	FramePr.Brd = ParaPr.Brd;
	FramePr.Shd = ParaPr.Shd;
};
Paragraph.prototype.IsDropCap = function()
{
	var oFramePr = this.Get_FramePr();
	return (oFramePr && oFramePr.DropCap);
};
/**
 * Whether a drop cap can be added
 * @returns {boolean}
 */
Paragraph.prototype.CanAddDropCap = function()
{
	for (var nPos = 0, nCount = this.Content.length; nPos < nCount; ++nPos)
	{
		var bResult = this.Content[nPos].CanAddDropCap();
		if (null !== bResult)
			return bResult;
	}

	return false;
};
Paragraph.prototype.Get_TextForDropCap = function(DropCapText, UseContentPos, ContentPos, Depth)
{
	var EndPos = ( true === UseContentPos ? ContentPos.Get(Depth) : this.Content.length - 1 );

	for (var Pos = 0; Pos <= EndPos; Pos++)
	{
		this.Content[Pos].Get_TextForDropCap(DropCapText, (true === UseContentPos && Pos === EndPos ? true : false), ContentPos, Depth + 1);

		if (true === DropCapText.Mixed && ( true === DropCapText.Check || DropCapText.Runs.length > 0 ))
			return;
	}
};
Paragraph.prototype.Split_DropCap = function(NewParagraph)
{
	// If there is a selection, then we check the elements up to the end of the selection; if there is anything other than text,
	// then we add only the first text element to the drop cap, otherwise we add everything from the start of the paragraph to
	// the end of the selection; in addition, we add all tabs at the start to the drop cap.

	var DropCapText = new CParagraphGetDropCapText();
	if (true == this.Selection.Use && this.Parent.IsSelectedSingleElement())
	{
		var SelSP = this.Get_ParaContentPos(true, true);
		var SelEP = this.Get_ParaContentPos(true, false);

		if (0 <= SelSP.Compare(SelEP))
			SelEP = SelSP;

		DropCapText.Check = true;
		this.Get_TextForDropCap(DropCapText, true, SelEP, 0);

		DropCapText.Check = false;
		this.Get_TextForDropCap(DropCapText, true, SelEP, 0);
	}
	else
	{
		DropCapText.Mixed = true;
		DropCapText.Check = false;
		this.Get_TextForDropCap(DropCapText, false);
	}

	var Count   = DropCapText.Text.length;
	var PrevRun = null;
	var CurrRun = null;

	for (var Pos = 0, ParaPos = 0, RunPos = 0; Pos < Count; Pos++)
	{
		if (PrevRun !== DropCapText.Runs[Pos])
		{
			PrevRun = DropCapText.Runs[Pos];
			CurrRun = new ParaRun(NewParagraph);
			CurrRun.Set_Pr(DropCapText.Runs[Pos].Pr.Copy());

			NewParagraph.Internal_Content_Add(ParaPos++, CurrRun, false);

			RunPos = 0;
		}

		CurrRun.Add_ToContent(RunPos++, DropCapText.Text[Pos], false);
	}

	if (Count > 0)
		return DropCapText.Runs[Count - 1].Get_CompiledPr(true);

	return null;
};
/**
 * Select the first character element in the paragraph, if there is one
 * @returns {boolean}
 */
Paragraph.prototype.SelectFirstLetter = function()
{
	var oStartPos = new AscWord.CParagraphContentPos();
	var oEndPos   = new AscWord.CParagraphContentPos();

	for (var nPos = 0, nCount = this.Content.length; nPos < nCount; ++nPos)
	{
		oStartPos.Update(nPos, 0);
		oEndPos.Update(nPos, 0);
		if (this.Content[nPos].GetFirstRunElementPos(para_Text, oStartPos, oEndPos, 1))
		{
			this.StartSelectionFromCurPos();
			this.SetSelectionContentPos(oStartPos, oEndPos, false);
			this.Document_SetThisElementCurrent();
			return true;
		}
	}

	return false;
};
/**
 * Check whether a drop cap can be added with the given selection
 * @returns {boolean}
 */
Paragraph.prototype.CheckSelectionForDropCap = function()
{
	var oSelectionStart = this.Get_ParaContentPos(true, true);
	var oSelectionEnd   = this.Get_ParaContentPos(true, false);

	if (0 <= oSelectionStart.Compare(oSelectionEnd))
		oSelectionEnd = oSelectionStart;

	var nEndPos = oSelectionEnd.Get(0);
	for (var nPos = 0; nPos <= nEndPos; ++nPos)
	{
		if (!this.Content[nPos].CheckSelectionForDropCap(nPos === nEndPos, oSelectionEnd, 1))
			return false;
	}

	return true;
};
Paragraph.prototype.Update_DropCapByLines = function(TextPr, Count, LineH, LineTA, LineTD, Before)
{
	if (null === TextPr)
		return;

	// We must make the height of this paragraph exactly Count * LineH
	this.Set_Spacing({Before : Before, After : 0, LineRule : linerule_Exact, Line : Count * LineH - 0.001}, false);

	var FontSize = 72;
	TextPr.FontSize = FontSize;

	g_oTextMeasurer.SetTextPr(TextPr, this.Get_Theme());
	g_oTextMeasurer.SetFontSlot(AscWord.fontslot_ASCII, 1);

	var TMetrics = {Ascent : null, Descent : null};
	this.private_RecalculateTextMetrics(TMetrics);

	var TDescent = TMetrics.Descent;
	var TAscent  = TMetrics.Ascent;

	var THeight = 0;
	if (null === TAscent || null === TDescent)
		THeight = g_oTextMeasurer.GetHeight();
	else
		THeight = -TDescent + TAscent;

	var EmHeight = THeight;

	var NewEmHeight = (Count - 1) * LineH + LineTA;
	var Koef        = NewEmHeight / EmHeight;

	var NewFontSize = TextPr.FontSize * Koef;
	TextPr.FontSize = parseInt(NewFontSize * 2) / 2;

	g_oTextMeasurer.SetTextPr(TextPr, this.Get_Theme());
	g_oTextMeasurer.SetFontSlot(AscWord.fontslot_ASCII, 1);

	var TNewMetrics = {Ascent : null, Descent : null};
	this.private_RecalculateTextMetrics(TNewMetrics);

	var TNewDescent = TNewMetrics.Descent;
	var TNewAscent  = TNewMetrics.Ascent;

	var TNewHeight = 0;
	if (null === TNewAscent || null === TNewDescent)
		TNewHeight = g_oTextMeasurer.GetHeight();
	else
		TNewHeight = -TNewDescent + TNewAscent;

	var Descent = g_oTextMeasurer.GetDescender();
	var Ascent  = g_oTextMeasurer.GetAscender();

	var Dy = Descent * (LineH * Count) / ( Ascent - Descent ) + TNewHeight - TNewAscent + LineTD;

	var PTextPr = new ParaTextPr({
		RFonts   : {Ascii : {Name : TextPr.RFonts.Ascii.Name, Index : -1}},
		FontSize : TextPr.FontSize,
		Position : Dy
	});

	this.SelectAll();
	this.Add(PTextPr);
	this.RemoveSelection();
};
Paragraph.prototype.Update_DropCapByHeight = function(_Height)
{
	// Look for the next paragraph to which the drop cap belongs
	var AnchorPara = this.Get_FrameAnchorPara();
	if (null === AnchorPara || AnchorPara.Lines.length <= 0)
		return 1;

	var Before = AnchorPara.Get_CompiledPr().ParaPr.Spacing.Before;
	var LineH  = AnchorPara.Lines[0].Bottom - AnchorPara.Lines[0].Top - Before;
	var LineTA = AnchorPara.Lines[0].Metrics.TextAscent2;
	var LineTD = AnchorPara.Lines[0].Metrics.TextDescent + AnchorPara.Lines[0].Metrics.LineGap;

	var Height = _Height - Before;

	this.Set_Spacing({LineRule : linerule_Exact, Line : Height}, false);

	// Count the number of lines
	var LinesCount = Math.ceil(Height / LineH);

	var TextPr = this.Internal_CalculateTextPr(this.Internal_GetStartPos());
	g_oTextMeasurer.SetTextPr(TextPr, this.Get_Theme());
	g_oTextMeasurer.SetFontSlot(AscWord.fontslot_ASCII, 1);

	var TMetrics = {Ascent : null, Descent : null};
	this.private_RecalculateTextMetrics(TMetrics);

	var TDescent = TMetrics.Descent;
	var TAscent  = TMetrics.Ascent;

	var THeight = 0;
	if (null === TAscent || null === TDescent)
		THeight = g_oTextMeasurer.GetHeight();
	else
		THeight = -TDescent + TAscent;

	var Koef = (Height - LineTD) / THeight;

	var NewFontSize = TextPr.FontSize * Koef;
	TextPr.FontSize = parseInt(NewFontSize * 2) / 2;

	g_oTextMeasurer.SetTextPr(TextPr, this.Get_Theme());
	g_oTextMeasurer.SetFontSlot(AscWord.fontslot_ASCII, 1);

	var TNewMetrics = {Ascent : null, Descent : null};
	this.private_RecalculateTextMetrics(TNewMetrics);

	var TNewDescent = TNewMetrics.Descent;
	var TNewAscent  = TNewMetrics.Ascent;

	var TNewHeight = 0;
	if (null === TNewAscent || null === TNewDescent)
		TNewHeight = g_oTextMeasurer.GetHeight();
	else
		TNewHeight = -TNewDescent + TNewAscent;

	var Descent = g_oTextMeasurer.GetDescender();
	var Ascent  = g_oTextMeasurer.GetAscender();

	var Dy = Descent * (Height) / ( Ascent - Descent ) + TNewHeight - TNewAscent + LineTD;

	var PTextPr = new ParaTextPr({
		RFonts   : {Ascii : {Name : TextPr.RFonts.Ascii.Name, Index : -1}},
		FontSize : TextPr.FontSize,
		Position : Dy
	});
	this.SelectAll();
	this.Add(PTextPr);
	this.RemoveSelection();

	return LinesCount;
};
Paragraph.prototype.Get_FrameAnchorPara = function()
{
	var FramePr = this.Get_FramePr();
	if (undefined === FramePr)
		return null;

	var Next = this.Get_DocumentNext();
	while (null != Next)
	{
		if (type_Paragraph === Next.GetType())
		{
			var NextFramePr = Next.Get_FramePr();
			if (undefined === NextFramePr || false === FramePr.Compare(NextFramePr))
				return Next;
		}

		Next = Next.Get_DocumentNext();
	}

	return Next;
};
/**
 * Split this paragraph, return the right part
 * @param {Paragraph} [newParagraph=undefined] If not set, then we create a new one
 * @param {AscWord.CParagraphContentPos} [contentPos=undefined]
 * @param {boolean} [isNoDuplicate=false] special mode for Split, see the SplitNoDuplicate function
 * @returns {Paragraph}
 */
Paragraph.prototype.Split = function(newParagraph, contentPos, isNoDuplicate)
{
	if (!contentPos)
		contentPos = this.Get_ParaContentPos(false, false);
	
	let textPr = this.Get_TextPr(contentPos);

	var oLogicDocument = this.GetLogicDocument();
	var oStyles        = oLogicDocument && oLogicDocument.GetStyles ? oLogicDocument.GetStyles() : null;
	if (oStyles instanceof AscWord.CStyles && (textPr.RStyle === oStyles.GetDefaultEndnoteReference() || textPr.RStyle === oStyles.GetDefaultFootnoteReference()))
	{
		textPr        = textPr.Copy();
		textPr.RStyle = undefined;
	}
	
	newParagraph = this.SplitContent(newParagraph, true, contentPos, isNoDuplicate);
	
	// Copy all settings to the new paragraph. We do this after the content of the paragraphs has been determined.
	// For the new paragraph the paragraph end settings are made as in the old one (this happens in the CopyPr function), and for the old one
	// we change them to the settings of the current run.
	this.CopyPr(newParagraph);
	this.TextPr.Clear_Style();
	this.TextPr.Apply_TextPr(textPr);

	// If a section ended on this paragraph, then move the section end to the new paragraph
	var SectPr = this.Get_SectionPr();
	if (undefined !== SectPr)
	{
		this.Set_SectionPr(undefined);
		newParagraph.Set_SectionPr(SectPr);
	}

	this.MoveCursorToEndPos(false, false);
	newParagraph.MoveCursorToStartPos(false);
	
	return newParagraph;
};
/**
 * Split the content of this paragraph, moving the given part to a new paragraph
 * @param {Paragraph} [newParagraph=undefined] If not set, then we create a new one
 * @param {boolean} [after=true] true - everything after the position is moved to the new paragraph, false - everything before the position
 * @param {AscWord.CParagraphContentPos} [contentPos=undefined]
 * @param {boolean} [isNoDuplicate=false] special mode for Split, see the SplitNoDuplicate function
 * @returns {Paragraph}
 */
Paragraph.prototype.SplitContent = function(newParagraph, after, contentPos, isNoDuplicate)
{
	if (!newParagraph)
		newParagraph = new AscWord.Paragraph();
	
	newParagraph.DeleteCommentOnRemove = false;
	this.DeleteCommentOnRemove          = false;
	
	// Reset the selection and the cursor
	this.RemoveSelection();
	newParagraph.RemoveSelection();
	
	if (!contentPos)
		contentPos = this.Get_ParaContentPos(false, false);
	
	let complexFields = this.GetComplexFieldsByPos(contentPos);
	for (let iField = 0, nFields = complexFields.length; iField < nFields; ++iField)
		complexFields[iField].StartCharsUpdate();
	
	var TextPr = this.Get_TextPr(contentPos);
	
	var oLogicDocument = this.GetLogicDocument();
	var oStyles        = oLogicDocument && oLogicDocument.GetStyles ? oLogicDocument.GetStyles() : null;
	if (oStyles instanceof AscWord.CStyles && (TextPr.RStyle === oStyles.GetDefaultEndnoteReference() || TextPr.RStyle === oStyles.GetDefaultFootnoteReference()))
	{
		TextPr        = TextPr.Copy();
		TextPr.RStyle = undefined;
	}
	
	let localTrack = false;
	if (oLogicDocument
		&& oLogicDocument.IsDocumentEditor()
		&& oLogicDocument.IsTrackRevisions())
	{
		localTrack = oLogicDocument.GetLocalTrackRevisions();
		oLogicDocument.SetLocalTrackRevisions(false);
	}
	
	let clearNotesOnPreDelete = true;
	if (oLogicDocument && oLogicDocument.IsDocumentEditor())
	{
		clearNotesOnPreDelete = oLogicDocument.ClearNotesOnPreDelete;
		oLogicDocument.ClearNotesOnPreDelete = false;
	}
	
	var nCurPos = contentPos.Get(0);
	if (true === isNoDuplicate)
	{
		newParagraph.Internal_Content_Remove2(0, newParagraph.Content.length);
		this.Content[nCurPos].SplitNoDuplicate(contentPos, 1, newParagraph);
		let newContent = [];
		if (after)
		{
			newContent = this.Content.slice(nCurPos + 1);
			this.RemoveFromContent(nCurPos + 1, this.Content.length - nCurPos - 1, false);
		}
		else
		{
			newContent = this.Content.slice(0, nCurPos + 1);
			this.RemoveFromContent(0, nCurPos + 1, false);
		}
		this.CheckParaEnd();
		newParagraph.ConcatContent(newContent);
		newParagraph.CorrectContent();
	}
	else
	{
		// Now we split our paragraph into three parts:
		// 1. Up to and including the element with number nCurPos (we leave this part in the original paragraph)
		// 2. After the element with number nCurPos (we add this part to the new paragraph)
		// 3. The new element obtained after splitting the element with number nCurPos, which we
		//    add to the start of the new paragraph.
		
		let newContent = [];
		if (after)
		{
			// Split the current element (the right, separated part is returned; if it is null, then we replace
			// it with an empty run with the given settings).
			var NewElement = this.Content[nCurPos].Split(contentPos, 1);
			
			if (null === NewElement)
			{
				NewElement = new AscWord.Run();
				NewElement.Set_Pr(TextPr.Copy());
			}
			
			newContent = this.Content.slice(nCurPos + 1);
			this.Internal_Content_Remove2(nCurPos + 1, this.Content.length - nCurPos - 1);
			newContent.splice(0, 0, NewElement);
		}
		else
		{
			
			this.Content[nCurPos].RemoveSelection();
			this.Content[nCurPos].Set_ParaContentPos(contentPos, 1);
			
			// Disable preDelete so that the internal content is not cleared, since we are moving the elements, not deleting them
			let _t = this;
			AscCommon.executeNoPreDelete(function()
			{
				// A special stub for strict editing. I.e. we allow adding a paragraph when the cursor is
				// at the start of the paragraph, so the current run need not be split because of current collisions in co-editing. (If the problem
				// with updating changes when splitting a run is solved, then this code can be merged back)
				if (_t.Content[nCurPos].IsCursorAtBegin())
				{
					if (nCurPos > 0)
					{
						newContent = _t.Content.slice(0, nCurPos);
						_t.Internal_Content_Remove2(0, nCurPos);
					}
					
					let newElement = new AscWord.Run();
					newElement.Set_Pr(TextPr.Copy());
					newContent.push(newElement);
				}
				else
				{
					// Split the current element (the right, separated part is returned; if it is null, then we replace
					// it with an empty run with the given settings).
					var NewElement = _t.Content[nCurPos].Split(contentPos, 1);
					
					if (null === NewElement)
					{
						NewElement = new AscWord.Run();
						NewElement.Set_Pr(TextPr.Copy());
					}
					
					newContent = _t.Content.slice(0, nCurPos + 1);
					_t.Internal_Content_Remove2(0, nCurPos + 1);
					_t.Internal_Content_Add(0, NewElement);
				}
			}, oLogicDocument, this);
		}
		
		this.CheckParaEnd();
		
		// Clear the new paragraph and add the Right element and NewContent to it
		newParagraph.Internal_Content_Remove2(0, newParagraph.Content.length);
		newParagraph.ConcatContent(newContent);
		newParagraph.CorrectContent();
	}
	
	if (false !== localTrack)
		oLogicDocument.SetLocalTrackRevisions(localTrack);
	
	if (oLogicDocument && oLogicDocument.IsDocumentEditor())
		oLogicDocument.ClearNotesOnPreDelete = clearNotesOnPreDelete;
	
	newParagraph.DeleteCommentOnRemove = true;
	this.DeleteCommentOnRemove          = true;
	
	for (let iField = 0, nFields = complexFields.length; iField < nFields; ++iField)
		complexFields[iField].FinishCharsUpdate();
	
	return newParagraph;
};
/**
 * Attach the content of paragraph Para to the current paragraph
 * @param Para {Paragraph}
 * @param [isUseConcatedStyle=false] {boolean}
 */
Paragraph.prototype.Concat = function(Para, isUseConcatedStyle)
{
	this.DeleteCommentOnRemove = false;
	Para.DeleteCommentOnRemove = false;

	let complexFields = this.GetComplexFieldsByPos(this.GetEndPos());
	Para.GetAllComplexFields(complexFields);
	
	for (let iField = 0, nFields = complexFields.length; iField < nFields; ++iField)
		complexFields[iField].StartCharsUpdate();

	// If paragraph Para had NearPos points that need to be tracked, move them to this paragraph
	var NearPosCount = Para.NearPosArray.length;
	for (var Pos = 0; Pos < NearPosCount; Pos++)
	{
		var ParaNearPos = Para.NearPosArray[Pos];

		// Replace the references to the paragraph (nested references need not be replaced, since we add the objects as a whole)
		ParaNearPos.Classes[0]        = this;
		ParaNearPos.NearPos.Paragraph = this;
		ParaNearPos.NearPos.ContentPos.Data[0] += this.Content.length;

		this.NearPosArray.push(ParaNearPos);
	}

	this.ConcatContent(Para.Content);

	// The class needs to be cleaned up to tell the internal classes that they are no longer used
	Para.ClearContent();

	// If a section ended on this paragraph, then delete this section
	this.Set_SectionPr(undefined);

	// If a section ended on the second paragraph, then move the section end to this paragraph
	var SectPr = Para.Get_SectionPr();
	if (undefined !== SectPr)
	{
		Para.Set_SectionPr(undefined);
		this.Set_SectionPr(SectPr);
	}

	this.DeleteCommentOnRemove = true;
	Para.DeleteCommentOnRemove = true;
	
	for (let iField = 0, nFields = complexFields.length; iField < nFields; ++iField)
		complexFields[iField].FinishCharsUpdate();

	if (true === isUseConcatedStyle)
		Para.CopyPr(this);
};
/**
 * Attach the content of paragraph oPara before the content of the current paragraph
 * @param oPara {Paragraph}
 * @param nSelection {number} -1 - select the left part
 *                             1 - select the right part
 *                             0 - put the cursor at the split place
 *                             null | undefined - do nothing
 */
Paragraph.prototype.ConcatBefore = function(oPara, nSelection)
{
	this.DeleteCommentOnRemove = false;
	oPara.DeleteCommentOnRemove = false;

	let complexFields = this.GetComplexFieldsByPos(this.GetStartPos());
	oPara.GetAllComplexFields(complexFields);
	for (let iField = 0, nFields = complexFields.length; iField < nFields; ++iField)
		complexFields[iField].StartCharsUpdate();

	// Remove the paragraph end mark from the paragraph being added
	oPara.RemoveParaEnd();

	// Adjust the positions for NearPos in the current paragraph
	for (let nPos = 0, nCount = this.NearPosArray.length; nPos < nCount; ++nPos)
	{
		var oParaNearPos = this.NearPosArray[nPos];

		oParaNearPos.NearPos.ContentPos.Data[0] += oPara.Content.length;
	}

	// If paragraph oPara had NearPos points that need to be tracked, move them to this paragraph
	for (let nPos = 0, nCount = oPara.NearPosArray.length; nPos < nCount; ++nPos)
	{
		var oParaNearPos = oPara.NearPosArray[nPos];

		oParaNearPos.Classes[0]        = this;
		oParaNearPos.NearPos.Paragraph = this;
		this.NearPosArray.push(oParaNearPos);
	}

	let nCount = oPara.Content.length;
	for (let nPos = 0; nPos < nCount; ++nPos)
	{
		this.AddToContent(nPos, oPara.Content[nPos].Copy(false, {CopyReviewPr : true}));
	}

	// The class needs to be cleaned up to tell the internal classes that they are no longer used
	oPara.ClearContent();

	// If a section ended on this paragraph, then delete this section
	oPara.Set_SectionPr(undefined);

	this.DeleteCommentOnRemove = true;
	oPara.DeleteCommentOnRemove = true;

	if (undefined !== nSelection && null !== nSelection)
	{
		this.RemoveSelection();
		if (0 === nSelection)
		{
			this.CurPos.ContentPos = nCount;
			this.Content[nCount].MoveCursorToStartPos();
		}
		else
		{
			let nStartPos, nEndPos;
			if (nSelection < 0)
			{
				nStartPos = 0;
				nEndPos   = nCount - 1;
			}
			else
			{
				nStartPos = nCount;
				nEndPos   = this.Content.length - 1;
			}

			for (let nPos = nStartPos; nPos <= nEndPos; ++nPos)
			{
				this.Content[nPos].SelectAll(1);
			}

			this.Selection.Use      = true;
			this.Selection.StartPos = nStartPos;
			this.Selection.EndPos   = nEndPos;
			this.CurPos.ContentPos  = nEndPos;
		}
	}
	
	for (let iField = 0, nFields = complexFields.length; iField < nFields; ++iField)
		complexFields[iField].FinishCharsUpdate();
};
/**
 * Copy the paragraph settings and the last text settings to the new paragraph
 */
Paragraph.prototype.Continue = function(NewParagraph)
{
	var TextPr;
	if (this.IsEmpty())
	{
		TextPr = this.TextPr.Value.Copy();
	}
	else
	{
		var CurPos = this.Get_ParaContentPos(false, false);

		if (!this.IsCursorAtEnd(CurPos))
		{
			var EndPos = this.Get_EndPos2(false);
			this.Set_ParaContentPos(EndPos, true, -1, -1);
			TextPr = this.Get_TextPr(this.Get_ParaContentPos(false, false)).Copy();
			this.Set_ParaContentPos(CurPos, false, -1, -1, false);
		}
		else
		{
			TextPr = this.Get_TextPr(this.Get_ParaContentPos(false, false)).Copy();
		}

		// 1. We do not continue the selection
		// 2. We do not continue the footnote style
		TextPr.HighLight = highlight_None;

		var oStyles;
		if (this.bFromDocument
			&& this.LogicDocument
			&& (oStyles = this.LogicDocument.GetStyles())
			&& (TextPr.RStyle === oStyles.GetDefaultFootnoteReference() || TextPr.RStyle === oStyles.GetDefaultEndnoteReference()))
		{
			TextPr.RStyle = undefined;
		}
	}

	// Copy the paragraph settings
	// For the new paragraph the paragraph end settings are made as in the old one (this happens in the CopyPr function), and for the old one
	// we change them to the settings of the current run.
	this.CopyPr(NewParagraph);

	// If the paragraph has numbering, then Word does not copy the settings of the last run to the paragraph end
	if (!this.HaveNumbering() && !this.Lock.Is_Locked())
	{
		this.TextPr.Clear_Style();
		this.TextPr.Apply_TextPr(TextPr);
	}

	NewParagraph.Internal_Content_Add(0, new ParaRun(NewParagraph));
	NewParagraph.Correct_Content();
	NewParagraph.MoveCursorToStartPos(false);

	// Set the settings for all runs
	// TODO: Actually there are 2 runs here, 1 that we just created, the second with para_End. Once we get rid of the second one, rework
	// this here.
	for (var Pos = 0, Count = NewParagraph.Content.length; Pos < Count; Pos++)
	{
		if (para_Run === NewParagraph.Content[Pos].Type)
			NewParagraph.Content[Pos].Set_Pr(TextPr.Copy());
	}

};
/**
 * The peculiarity and difference of this split from the ordinary one is that we do not try to
 * make duplicates of the split elements (except the run), instead we leave the element itself on the left, and move its split inner elements
 * to the right part.
 * For example, when splitting an InlineLevelSdt we do not get 2 copied controls, we leave the starting one on the left,
 * and on the right there will be its split content. With such a split, elements such as controls, fields, hyperlinks, etc. will not
 * be duplicated.
 * NB: The function does not track marks such as comments and complex fields, so this must be kept in mind when splitting
 * @param {AscWord.CParagraphContentPos} oContentPos
 * @param {Paragraph} [oNewParagraph=undefined]
 * @returns {Paragraph}
 */
Paragraph.prototype.SplitNoDuplicate = function(oContentPos, oNewParagraph)
{
	return this.Split(oNewParagraph, oContentPos, true);
};
//----------------------------------------------------------------------------------------------------------------------
// Undo/Redo functions
//----------------------------------------------------------------------------------------------------------------------
Paragraph.prototype.GetSelectionState = function()
{
	var ParaState    = {};
	ParaState.CurPos = {
		X          : this.CurPos.X,
		Y          : this.CurPos.Y,
		Line       : this.CurPos.Line,
		Range      : this.CurPos.Range,
		ContentPos : this.Get_ParaContentPos(false, false),
		RealX      : this.CurPos.RealX,
		RealY      : this.CurPos.RealY,
		PagesPos   : this.CurPos.PagesPos
	};

	ParaState.Selection = {
		Start    : this.Selection.Start,
		Use      : this.Selection.Use,
		StartPos : 0,
		EndPos   : 0,
		Flag     : this.Selection.Flag
	};

	if (true === this.Selection.Use)
	{
		ParaState.Selection.StartPos = this.Get_ParaContentPos(true, true);
		ParaState.Selection.EndPos   = this.Get_ParaContentPos(true, false);
	}

	return [ParaState];
};
Paragraph.prototype.SetSelectionState = function(State, StateIndex)
{
	if (State.length <= 0)
		return;

	var ParaState = State[StateIndex];
	
	this.RemoveSelection();
	this.Set_ParaContentPos(ParaState.CurPos.ContentPos, true, -1, -1, false);
	
	this.CurPos.X        = ParaState.CurPos.X;
	this.CurPos.Y        = ParaState.CurPos.Y;
	this.CurPos.Line     = ParaState.CurPos.Line;
	this.CurPos.Range    = ParaState.CurPos.Range;
	this.CurPos.RealX    = ParaState.CurPos.RealX;
	this.CurPos.RealY    = ParaState.CurPos.RealY;
	this.CurPos.PagesPos = ParaState.CurPos.PagesPos;
	
	this.Selection.Start = ParaState.Selection.Start;
	this.Selection.Use   = ParaState.Selection.Use;
	this.Selection.Flag  = ParaState.Selection.Flag;
	
	if (true === this.Selection.Use)
		this.Set_SelectionContentPos(ParaState.Selection.StartPos, ParaState.Selection.EndPos);
};
Paragraph.prototype.Get_ParentObject_or_DocumentPos = function()
{
	this.Parent.Update_ContentIndexing();
	return this.Parent.Get_ParentObject_or_DocumentPos(this.Index);
};
Paragraph.prototype.Refresh_RecalcData = function(Data)
{
	var Type = Data.Type;

	var bNeedRecalc = false;

	var CurPage = 0;

	switch (Type)
	{
		case AscDFH.historyitem_Paragraph_AddItem:
		case AscDFH.historyitem_Paragraph_RemoveItem:
		{
			var nDataPos = 0;
			if (Data instanceof CChangesParagraphAddItem || Data instanceof CChangesParagraphRemoveItem)
				nDataPos = Data.GetMinPos();
			else if (undefined !== Data.Pos)
				nDataPos = Data.Pos;

			for (CurPage = this.Pages.length - 1; CurPage > 0; CurPage--)
			{
				if (nDataPos > this.Lines[this.Pages[CurPage].StartLine].Get_StartPos())
					break;
			}

			this.RecalcInfo.Set_Type_0(pararecalc_0_All);
			bNeedRecalc = true;
			break;
		}
		case AscDFH.historyitem_Paragraph_Numbering:
		case AscDFH.historyitem_Paragraph_PStyle:
		case AscDFH.historyitem_Paragraph_Pr:
		case AscDFH.historyitem_Paragraph_PresentationPr_Bullet:
		case AscDFH.historyitem_Paragraph_PresentationPr_Level:
		{
			this.RecalcInfo.Set_Type_0(pararecalc_0_All);
			bNeedRecalc = true;

			this.CompiledPr.NeedRecalc = true;
			this.Recalc_RunsCompiledPr();

			break;
		}
		case AscDFH.historyitem_Paragraph_Bidi:
		case AscDFH.historyitem_Paragraph_Align:
		case AscDFH.historyitem_Paragraph_DefaultTabSize:
		case AscDFH.historyitem_Paragraph_Ind_First:
		case AscDFH.historyitem_Paragraph_Ind_Left:
		case AscDFH.historyitem_Paragraph_Ind_Right:
		case AscDFH.historyitem_Paragraph_ContextualSpacing:
		case AscDFH.historyitem_Paragraph_KeepLines:
		case AscDFH.historyitem_Paragraph_KeepNext:
		case AscDFH.historyitem_Paragraph_PageBreakBefore:
		case AscDFH.historyitem_Paragraph_Spacing_Line:
		case AscDFH.historyitem_Paragraph_Spacing_LineRule:
		case AscDFH.historyitem_Paragraph_Spacing_Before:
		case AscDFH.historyitem_Paragraph_Spacing_After:
		case AscDFH.historyitem_Paragraph_Spacing_AfterAutoSpacing:
		case AscDFH.historyitem_Paragraph_Spacing_BeforeAutoSpacing:
		case AscDFH.historyitem_Paragraph_WidowControl:
		case AscDFH.historyitem_Paragraph_Tabs:
		case AscDFH.historyitem_Paragraph_Borders_Between:
		case AscDFH.historyitem_Paragraph_Borders_Bottom:
		case AscDFH.historyitem_Paragraph_Borders_Left:
		case AscDFH.historyitem_Paragraph_Borders_Right:
		case AscDFH.historyitem_Paragraph_Borders_Top:
		case AscDFH.historyitem_Paragraph_FramePr:
		{
			bNeedRecalc = true;
			break;
		}
		case AscDFH.historyitem_Paragraph_Shd_Value:
		case AscDFH.historyitem_Paragraph_Shd_Color:
		case AscDFH.historyitem_Paragraph_Shd_Unifill:
		case AscDFH.historyitem_Paragraph_Shd:
		{
			if (this.Parent)
			{
				var oDrawingShape = this.Parent.Is_DrawingShape(true);
				if (oDrawingShape && oDrawingShape.getObjectType && oDrawingShape.getObjectType() === AscDFH.historyitem_type_Shape)
				{
					if (oDrawingShape.chekBodyPrTransform(oDrawingShape.getBodyPr()) || oDrawingShape.checkContentWordArt(oDrawingShape.getDocContent()))
					{
						bNeedRecalc = true;
					}
				}

				// TODO: When the recalculation of table headers is redone into a proper scheme, without copying,
				// this stub will need to be removed
				if (this.Parent.IsTableHeader())
					bNeedRecalc = true;
			}
			break;
		}
		case AscDFH.historyitem_Paragraph_SectionPr:
		{
			let logicDocument = this.GetLogicDocument();
			if (logicDocument instanceof AscWord.Document)
			{
				// TODO: When a paragraph is deleted, we delete the section in it. And the paragraph no longer lies anywhere,
				//       and the position of the section can no longer be determined. Ideally we should walk through the calculated pages,
				//       find the deleted section, and start the calculation from the starting point of the section (or write into the section
				//       the calculated information about where the section was located). Currently in this situation
				//       we recalculate the document from the very beginning
				
				let documentSections = logicDocument.GetSections();
				let sectionIndex     = documentSections.GetIndexByElement(this);
				let firstParagraph   = documentSections.GetFirstParagraph(-1 !== sectionIndex ? sectionIndex : 0);

				if (firstParagraph)
					firstParagraph.Refresh_RecalcData2();
			}

			break;
		}
		case AscDFH.historyitem_Paragraph_PrChange:
		{
			if (Data instanceof CChangesParagraphPrChange && Data.IsChangedNumbering())
				bNeedRecalc = true;

			break;
		}
		case AscDFH.historyitem_Paragraph_SuppressLineNumbers:
		{
			AscCommon.History.AddLineNumbersToRecalculateData();
			break;
		}
	}

	if (true === bNeedRecalc)
	{
		var Prev = this.Get_DocumentPrev();
		if (0 === CurPage && null != Prev && type_Paragraph === Prev.GetType() && true === Prev.Get_CompiledPr2(false).ParaPr.KeepNext)
			Prev.Refresh_RecalcData2(Prev.Pages.length - 1);

		// Tell the parent class that changes occurred in the element with number this.Index and on the page
		// this.PageNum
		return this.Refresh_RecalcData2(CurPage);
	}
};
Paragraph.prototype.Refresh_RecalcData2 = function(CurPage)
{
	if (!CurPage)
		CurPage = 0;

	// If Index < 0, it means this element has not yet been added to the parent class
	if (this.Index >= 0)
		this.Parent.Refresh_RecalcData2(this.Index, this.GetRelativePage(CurPage));
};
//----------------------------------------------------------------------------------------------------------------------
// Functions for co-editing
//----------------------------------------------------------------------------------------------------------------------
Paragraph.prototype.Write_ToBinary2 = function(Writer)
{
	Writer.WriteLong(AscDFH.historyitem_type_Paragraph);

	// String2   : Id
	// Variable  : ParaPr
	// String2   : Id TextPr
	// Long      : number of elements
	// Array of String2 : array with the element Ids
	// Flags     : 0 - bFromDocument, 1 - paraId -> Long, 2 - textId -> Long

	Writer.WriteString2("" + this.Id);

	var PrForWrite, TextPrForWrite, ContentForWrite;
	if (this.StartState)
	{
		PrForWrite     = this.StartState.Pr;
		TextPrForWrite = this.StartState.TextPr;
		ContentForWrite = this.StartState.Content;
		this.StartState = null;
	}
	else
	{
		PrForWrite     = this.Pr;
		TextPrForWrite = this.TextPr;
		ContentForWrite = this.Content;
	}

	PrForWrite.Write_ToBinary(Writer);
	Writer.WriteString2("" + TextPrForWrite.Get_Id());

	var Count = ContentForWrite.length;
	Writer.WriteLong(Count);

	for (var Index = 0; Index < Count; Index++)
	{
		Writer.WriteString2("" + ContentForWrite[Index].Get_Id());
	}
	
	let startPos = Writer.GetCurPosition();
	Writer.Skip(4);
	
	let flags = 0;
	if (this.bFromDocument)
		flags |= 1;
	
	if (this.ParaId)
	{
		Writer.WriteLong(this.ParaId);
		flags |= 2;
	}
	
	if (this.TextId)
	{
		Writer.WriteLong(this.TextId);
		flags |= 4;
	}
	
	let endPos = Writer.GetCurPosition();
	Writer.Seek(startPos);
	Writer.WriteLong(flags);
	Writer.Seek(endPos);
	
};
Paragraph.prototype.Read_FromBinary2 = function(Reader)
{
	// String2   : Id
	// Variable  : ParaPr
	// String2   : Id TextPr
	// Long      : number of elements
	// Array of String2 : array with the element Ids
	// Flags     : 0 - bFromDocument, 1 - paraId -> Long, 2 - textId -> Long

	this.Id = Reader.GetString2();

	this.Pr = new CParaPr();
	this.Pr.Read_FromBinary(Reader);
	this.TextPr = g_oTableId.Get_ById(Reader.GetString2());

	this.Next = null;
	this.Prev = null;

	this.Content = [];
	var Count    = Reader.GetLong();
	for (var Index = 0; Index < Count; Index++)
	{
		var Element = g_oTableId.Get_ById(Reader.GetString2());

		if (null != Element)
		{
			this.Content.push(Element);
			if (Element.SetParagraph)
				Element.SetParagraph(this);
		}
	}
	
	let flags = Reader.GetLong();
	
	this.bFromDocument = !!(flags & 1);
	
	this.ParaId = (flags & 2 ? Reader.GetLong() : undefined);
	this.TextId = (flags & 4 ? Reader.GetLong() : undefined);
	
	if (!this.bFromDocument)
		this.Numbering = new ParaPresentationNumbering();
	
	this.PageNum = 0;
};
Paragraph.prototype.Get_SelectionState2 = function()
{
	var ParaState = {};

	ParaState.Id     = this.Get_Id();
	ParaState.CurPos =
		{
			X          : this.CurPos.X,
			Y          : this.CurPos.Y,
			Line       : this.CurPos.Line,
			ContentPos : this.Get_ParaContentPos(false, false),
			RealX      : this.CurPos.RealX,
			RealY      : this.CurPos.RealY,
			PagesPos   : this.CurPos.PagesPos
		};

	ParaState.Selection =
		{
			Start    : this.Selection.Start,
			Use      : this.Selection.Use,
			StartPos : 0,
			EndPos   : 0,
			Flag     : this.Selection.Flag
		};

	if (true === this.Selection.Use)
	{
		ParaState.Selection.StartPos = this.Get_ParaContentPos(true, true);
		ParaState.Selection.EndPos   = this.Get_ParaContentPos(true, false);
	}

	return ParaState;
};
Paragraph.prototype.Set_SelectionState2 = function(ParaState)
{
	this.CurPos.X        = ParaState.CurPos.X;
	this.CurPos.Y        = ParaState.CurPos.Y;
	this.CurPos.Line     = ParaState.CurPos.Line;
	this.CurPos.RealX    = ParaState.CurPos.RealX;
	this.CurPos.RealY    = ParaState.CurPos.RealY;
	this.CurPos.PagesPos = ParaState.CurPos.PagesPos;

	this.Set_ParaContentPos(ParaState.CurPos.ContentPos, true, -1, -1);

	this.RemoveSelection();

	this.Selection.Start = ParaState.Selection.Start;
	this.Selection.Use   = ParaState.Selection.Use;
	this.Selection.Flag  = ParaState.Selection.Flag;

	if (true === this.Selection.Use)
		this.Set_SelectionContentPos(ParaState.Selection.StartPos, ParaState.Selection.EndPos)
};
//----------------------------------------------------------------------------------------------------------------------
// Functions for working with comments
//----------------------------------------------------------------------------------------------------------------------
Paragraph.prototype.AddComment = function(Comment, bStart, bEnd)
{
	if (this.ApplyToAll)
	{
		if (true === bEnd)
		{
			var EndContentPos = this.Get_EndPos(false);

			var CommentEnd = new AscCommon.ParaComment(false, Comment.Get_Id());
			Comment.SetRangeEnd(CommentEnd.GetId());

			var EndPos = EndContentPos.Get(0);

			// Any other elements we include in the comment entirely
			if (para_Run === this.Content[EndPos].Type)
			{
				var NewElement = this.Content[EndPos].Split(EndContentPos, 1);

				if (null !== NewElement)
					this.Internal_Content_Add(EndPos + 1, NewElement);
			}

			this.Internal_Content_Add(EndPos + 1, CommentEnd);
		}

		if (true === bStart)
		{
			var StartContentPos = this.Get_StartPos();

			var CommentStart = new AscCommon.ParaComment(true, Comment.Get_Id());
			Comment.SetRangeStart(CommentStart.GetId());

			var StartPos = StartContentPos.Get(0);

			// Any other elements we include in the comment entirely
			if (para_Run === this.Content[StartPos].Type)
			{
				var NewElement = this.Content[StartPos].Split(StartContentPos, 1);

				if (null !== NewElement)
					this.Internal_Content_Add(StartPos + 1, NewElement);

				this.Internal_Content_Add(StartPos + 1, CommentStart);
			}
			else
			{
				this.Internal_Content_Add(StartPos, CommentStart);
			}
		}
	}
	else
	{
		if (true === this.Selection.Use)
		{
			var StartContentPos = this.Get_ParaContentPos(true, true);
			var EndContentPos   = this.Get_ParaContentPos(true, false);

			if (StartContentPos.Compare(EndContentPos) > 0)
			{
				var Temp        = StartContentPos;
				StartContentPos = EndContentPos;
				EndContentPos   = Temp;
			}

			if (true === bEnd)
			{
				var CommentEnd = new AscCommon.ParaComment(false, Comment.Get_Id());
				Comment.SetRangeEnd(CommentEnd.GetId());

				var EndPos = EndContentPos.Get(0);

				// Any other elements we include in the comment entirely
				if (para_Run === this.Content[EndPos].Type)
				{
					var NewElement = this.Content[EndPos].Split(EndContentPos, 1);

					if (null !== NewElement)
						this.Internal_Content_Add(EndPos + 1, NewElement);
				}

				this.Internal_Content_Add(EndPos + 1, CommentEnd);
				this.Selection.EndPos = EndPos + 1;
			}

			if (true === bStart)
			{
				var CommentStart = new AscCommon.ParaComment(true, Comment.Get_Id());
				Comment.SetRangeStart(CommentStart.GetId());

				var StartPos = StartContentPos.Get(0);

				// Any other elements we include in the comment entirely
				if (para_Run === this.Content[StartPos].Type)
				{
					var NewElement = this.Content[StartPos].Split(StartContentPos, 1);

					if (null !== NewElement)
					{
						this.Internal_Content_Add(StartPos + 1, NewElement);
						NewElement.SelectAll();
					}

					this.Internal_Content_Add(StartPos + 1, CommentStart);
					this.Selection.StartPos = StartPos + 1;
				}
				else
				{
					this.Internal_Content_Add(StartPos, CommentStart);
					this.Selection.StartPos = StartPos;
				}
			}
		}
		else
		{
			var ContentPos = this.Get_ParaContentPos(false, false);

			if (true === bEnd)
			{
				var CommentEnd = new AscCommon.ParaComment(false, Comment.Get_Id());
				Comment.SetRangeEnd(CommentEnd.GetId());

				var EndPos = ContentPos.Get(0);

				// Any other elements we include in the comment entirely
				if (para_Run === this.Content[EndPos].Type)
				{
					var NewElement = this.Content[EndPos].Split(ContentPos, 1);

					if (null !== NewElement)
						this.Internal_Content_Add(EndPos + 1, NewElement);
				}

				this.Internal_Content_Add(EndPos + 1, CommentEnd);
			}

			if (true === bStart)
			{
				var CommentStart = new AscCommon.ParaComment(true, Comment.Get_Id());
				Comment.SetRangeStart(CommentStart.GetId());

				var StartPos = ContentPos.Get(0);

				// Any other elements we include in the comment entirely
				if (para_Run === this.Content[StartPos].Type)
				{
					var NewElement = this.Content[StartPos].Split(ContentPos, 1);

					if (null !== NewElement)
						this.Internal_Content_Add(StartPos + 1, NewElement);

					this.Internal_Content_Add(StartPos + 1, CommentStart);
				}
				else
				{
					this.Internal_Content_Add(StartPos, CommentStart);
				}
			}
		}
	}

	this.Correct_Content();
};
Paragraph.prototype.AddCommentToDrawingObject = function(oComment, sId)
{
	var oStartPos = this.Get_DrawingObjectContentPos(sId);
	var nDepth = 0;
	if (!oStartPos || (nDepth = oStartPos.GetDepth()) <= 0)
		return;

	var oEndPos = oStartPos.Copy();
	oEndPos.Update2(oEndPos.Get(nDepth) + 1, nDepth);

	var oState = this.SaveSelectionState();

	this.Set_ParaContentPos(oStartPos, false, -1, -1);
	this.StartSelectionFromCurPos();
	this.SetSelectionContentPos(oStartPos, oEndPos, false);

	if (this.CanAddComment())
		this.AddComment(oComment, true, true);

	this.LoadSelectionState(oState);
};
Paragraph.prototype.CanAddComment = function()
{
	if (this.ApplyToAll)
	{
		var oState = this.Get_SelectionState2();
		this.SetApplyToAll(false);
		this.SelectAll(1);
		var isCanAdd = this.CanAddComment();
		this.Set_SelectionState2(oState);
		this.SetApplyToAll(true);
		return isCanAdd;
	}

	if (true === this.Selection.Use && true !== this.IsSelectionEmpty())
	{
		var nStartPos = this.Selection.StartPos <= this.Selection.EndPos ? this.Selection.StartPos : this.Selection.EndPos;
		var nEndPos   = this.Selection.StartPos <= this.Selection.EndPos ? this.Selection.EndPos : this.Selection.StartPos;

		for (var nPos = nStartPos; nPos <= nEndPos; ++nPos)
		{
			if (this.Content[nPos].CanAddComment && !this.Content[nPos].CanAddComment())
				return false;
		}

		return true;
	}

	if (this.Content[this.CurPos.ContentPos].CanAddComment && !this.Content[this.CurPos.ContentPos].CanAddComment())
		return false;

	var oNext = this.GetNextRunElement();
	var oPrev = this.GetPrevRunElement();

	return !!((oNext && para_Text === oNext.Type) || (oPrev && para_Text === oPrev.Type));
};
Paragraph.prototype.RemoveCommentMarks = function(Id)
{
	var Count = this.Content.length;
	for (var Pos = 0; Pos < Count; Pos++)
	{
		var Item = this.Content[Pos];
		if (para_Comment === Item.Type && Id === Item.CommentId)
		{
			this.Internal_Content_Remove(Pos);
			Pos--;
			Count--;
		}
	}
};
Paragraph.prototype.GetCommentMark = function(sId, isStart)
{
	for (var nPos = 0, nCount = this.Content.length; nPos < nCount; ++nPos)
	{
		var oElement = this.Content[nPos];
		if (para_Comment === oElement.Type
			&& sId === oElement.GetCommentId()
			&& isStart === oElement.IsCommentStart())
		{
			return oElement;
		}
	}

	return null;
};
Paragraph.prototype.MoveCursorToCommentMark = function(oParaComment)
{
	for (var nPos = 0, nCount = this.Content.length; nPos < nCount; ++nPos)
	{
		var oItem = this.Content[nPos];
		if (oItem === oParaComment)
		{
			if (oItem.IsCommentStart())
			{
				nPos++;
				while (nPos < this.Content.length)
				{
					if (this.Content[nPos].IsCursorPlaceable())
					{
						this.Content[nPos].SetThisElementCurrent();
						this.Content[nPos].MoveCursorToStartPos();
						return;
					}

					nPos++;
				}
			}
			else
			{
				nPos--;
				while (nPos >= 0)
				{
					if (this.Content[nPos].IsCursorPlaceable())
					{
						this.Content[nPos].SetThisElementCurrent();
						this.Content[nPos].MoveCursorToEndPos();
						return;
					}

					nPos--;
				}
			}

			break;
		}
	}

	this.MoveCursorToStartPos();
	this.Document_SetThisElementCurrent(false);
};
Paragraph.prototype.GetCurrentComments = function(oComments)
{
	if (!oComments)
		oComments = {};

	var oInfo = this.GetEndInfoByPage(-1);
	var arrCurComments = oInfo ? oInfo.GetComments() : [];

	if (this.IsSelectionUse())
	{
		var nStartPos = this.Selection.StartPos;
		var nEndPos   = this.Selection.EndPos;

		if (nStartPos > nEndPos)
		{
			var nTemp = nStartPos;
			nStartPos = nEndPos;
			nEndPos   = nTemp;
		}

		for (var nCommentIndex = 0, nCommentsCount = arrCurComments.length; nCommentIndex < nCommentsCount; ++nCommentIndex)
		{
			oComments[arrCurComments[nCommentIndex]] = 1;
		}

		for (var nPos = 0, nLastPos = Math.min(this.Content.length - 1, nStartPos); nPos < nLastPos; ++nPos)
		{
			var oElement = this.Content[nPos];
			if (para_Comment === oElement.Type)
			{
				if (oElement.IsCommentStart())
					oComments[oElement.GetCommentId()] = 1;
				else
					delete oComments[oElement.GetCommentId()];
			}
		}

		for (var nPos = nStartPos, nLastPos = Math.min(this.Content.length - 1, nEndPos); nPos < nLastPos; ++nPos)
		{
			var oElement = this.Content[nPos];
			if (para_Comment === oElement.Type)
			{
				oComments[oElement.GetCommentId()] = 1;
			}
		}
	}
	else
	{
		for (var nCommentIndex = 0, nCommentsCount = arrCurComments.length; nCommentIndex < nCommentsCount; ++nCommentIndex)
		{
			oComments[arrCurComments[nCommentIndex]] = 1;
		}

		for (var nPos = 0, nLastPos = Math.min(this.Content.length - 1, this.CurPos.ContentPos); nPos < nLastPos; ++nPos)
		{
			var oElement = this.Content[nPos];
			if (para_Comment === oElement.Type)
			{
				if (oElement.IsCommentStart())
					oComments[oElement.GetCommentId()] = 1;
				else
					delete oComments[oElement.GetCommentId()];
			}
		}


	}

	return oComments;
};
//----------------------------------------------------------------------------------------------------------------------
// SpellCheck
//----------------------------------------------------------------------------------------------------------------------
/**
 * @returns {AscWord.CParagraphSpellChecker}
 */
Paragraph.prototype.GetSpellChecker = function()
{
	return this.SpellChecker;
};
Paragraph.prototype.RestartSpellCheck = function()
{
	this.RecalcInfo.NeedSpellCheck();

	this.Recalc_CompiledPr();

	for (let nIndex = 0, nCount = this.Content.length; nIndex < nCount; nIndex++)
	{
		this.Content[nIndex].RestartSpellCheck();
	}
	let oSpelling = this.getSpelling();
	if(oSpelling)
	{
		oSpelling.AddParagraphToCheck(this);
	}
};
Paragraph.prototype.RequestSpellCheck = function()
{
	if (this.RecalcInfo.SpellCheck)
	{
		let oSpelling = this.getSpelling();
		if(oSpelling)
		{
			oSpelling.AddParagraphToCheck(this);
		}
		
		let textAnnotator = this.getCustomTextAnnotator();
		if (textAnnotator)
			textAnnotator.addParagraphToCheck(this);
	}
};
/**
 * Perform the spell check.
 * @param isForceFullCheck {boolean} force the paragraph to be checked entirely, even if it is large
 * @return {boolean} true - the check went through to the end, false - the paragraph is too large and the check was not completed in one go
 */
Paragraph.prototype.ContinueSpellCheck = function(isForceFullCheck)
{
	var oLogicDocument = this.GetLogicDocument();
	if (!this.RecalcInfo.SpellCheck || !oLogicDocument)
	{
		this.RecalcInfo.SpellCheck = false;
		return true;
	}

	this.SpellChecker.UpdateSettings(oLogicDocument.GetSpellCheckManager().GetSettings());

	if (!this.private_CollectSpellCheckerElements(isForceFullCheck))
		return false;

	this.private_CheckDropCapForSpellCheck();

	// A situation is possible when there are no new words to check, but a redraw is needed,
	// since one of the old ones was deleted or became the current one, and we need to remove the underline
	if (!this.SpellChecker.Check(oLogicDocument.GetRecalcId()))
		this.ReDraw();

	this.RecalcInfo.SpellCheck = false;

	return true;
};
Paragraph.prototype.private_CollectSpellCheckerElements = function(isForceFullCheck)
{
	let oCollector = this.SpellChecker.GetCollector(isForceFullCheck);
	let nStartPos  = oCollector.GetPos(0);

	for (let nPos = nStartPos, nCount = this.Content.length; nPos < nCount; ++nPos)
	{
		let oItem = this.Content[nPos];

		oCollector.UpdatePos(nPos, 0);
		oItem.CheckSpelling(oCollector, 1);

		if (oCollector.IsExceedLimit())
			break;
	}

	if (oCollector.IsExceedLimit())
	{
		this.SpellChecker.Pause(oCollector);
		return false;
	}

	this.SpellChecker.OnEndCollectingElements();

	return true;
};
Paragraph.prototype.private_CheckDropCapForSpellCheck = function()
{
	let oPrevParagraph = this.Get_DocumentPrev();
	if (!oPrevParagraph || !oPrevParagraph.IsParagraph() || !oPrevParagraph.IsDropCap())
		return;

	let oElement = this.SpellChecker.GetElement(0);
	if (!oElement || oElement.IsCorrect())
		return;

	let oRunElements = new CParagraphRunElements(oElement.GetStartPos(), 10, null, true);
	this.GetPrevRunElements(oRunElements);

	let arrElements = oRunElements.GetElements();
	for (let nIndex = 0, nCount = arrElements.length; nIndex < nCount; ++nIndex)
	{
		var oRunItem = arrElements[nIndex];
		if (!oRunItem.IsDrawing() || oRunItem.IsInline())
			return;
	}

	oElement.SetCorrect();
};
Paragraph.prototype.ReplaceMisspelledWord = function(Word, oElement)
{
	var Element = null;
	if (oElement)
	{
		for (var nWordId in this.SpellChecker.Elements)
		{
			if (oElement === this.SpellChecker.Elements[nWordId])
			{
				Element = oElement;
				break;
			}
		}
	}

	if (!Element)
		return;

	var isEnding = false;
	if (Element.GetEnding() && Element.GetEnding() === Word.charCodeAt(Word.length - 1))
	{
		Word     = Word.substr(0, Word.length - 1);
		isEnding = true;
	}

	if (Element.GetPrefix() && Element.GetPrefix() === Word.charCodeAt(0))
		Word = Word.substr(1);

	// First insert the new word
	var startRun = Element.GetStartRun();
	var inRunPos = Element.GetStartInRunPos();
	startRun.AddText(Word, inRunPos);

	// Delete the old word
	var StartPos = Element.GetStartPos();
	var EndPos   = Element.GetEndPos();

	// If comments fall into the text, then they must first be deleted separately
	var CommentsToDelete = {};
	var EPos             = EndPos.Get(0);
	var SPos             = StartPos.Get(0);
	for (var Pos = SPos; Pos <= EPos; Pos++)
	{
		var Item = this.Content[Pos];
		if (para_Comment === Item.Type)
			CommentsToDelete[Item.CommentId] = true;
	}

	if(this.LogicDocument)
	{
		for (var CommentId in CommentsToDelete)
		{
			this.LogicDocument.RemoveComment(CommentId, true, false);
		}
	}

	this.Set_SelectionContentPos(StartPos, EndPos);
	this.Selection.Use  = true;
	this.Selection.Flag = selectionflag_Common;

	this.Remove();

	this.RemoveSelection();
	this.Set_ParaContentPos(StartPos, true, -1, -1);
	if (isEnding)
		this.MoveCursorRight(false, false);

	this.RecalcInfo.Set_Type_0(pararecalc_0_All);

	Element.Checked = null;
};
Paragraph.prototype.IgnoreMisspelledWord = function(oElement)
{
	if (oElement)
	{
		for (var nWordId in this.SpellChecker.Elements)
		{
			if (oElement === this.SpellChecker.Elements[nWordId])
			{
				oElement.Checked = true;
				this.ReDraw();
			}
		}
	}
};
Paragraph.prototype.CanAddSectionPr = function()
{
	let logicDocument = this.GetLogicDocument();
	return (logicDocument
		&& logicDocument.IsDocumentEditor()
		&& this.IsUseInDocument()
		&& !this.IsTableCellContent()
		&& this.GetTopDocumentContent() === logicDocument);
};
//----------------------------------------------------------------------------------------------------------------------
// Search
//----------------------------------------------------------------------------------------------------------------------
Paragraph.prototype.Search = function(oSearchEngine, nType)
{
	var oParaSearch = new AscCommonWord.CParagraphSearch(this, oSearchEngine, nType);
	for (var nPos = 0, nContentLen = this.Content.length; nPos < nContentLen; ++nPos)
	{
		this.Content[nPos].Search(oParaSearch);
	}
};
Paragraph.prototype.GetSearchElementId = function(bNext, bCurrent)
{
	// Determine the position from which we will search for the nearest found element
	var ContentPos = null;

	if ( true === bCurrent )
	{
		if ( true === this.Selection.Use )
		{
			var SSelContentPos = this.Get_ParaContentPos( true, true );
			var ESelContentPos = this.Get_ParaContentPos( true, false );

			if ( SSelContentPos.Compare( ESelContentPos ) > 0 )
			{
				var Temp = ESelContentPos;
				ESelContentPos = SSelContentPos;
				SSelContentPos = Temp;
			}

			if ( true === bNext )
				ContentPos = ESelContentPos;
			else
				ContentPos = SSelContentPos;
		}
		else
			ContentPos = this.Get_ParaContentPos( false, false );
	}
	else
	{
		if ( true === bNext )
			ContentPos = this.Get_StartPos();
		else
			ContentPos = this.Get_EndPos( false );
	}

	// Search for the nearest element
	if ( true === bNext )
	{
		var StartPos = ContentPos.Get(0);
		var ContentLen = this.Content.length;

		for ( var CurPos = StartPos; CurPos < ContentLen; CurPos++ )
		{
			var ElementId = this.Content[CurPos].GetSearchElementId( true, CurPos === StartPos, ContentPos, 1 );
			if ( null !== ElementId )
				return ElementId;
		}
	}
	else
	{
		var StartPos = ContentPos.Get(0);
		var ContentLen = this.Content.length;

		for ( var CurPos = StartPos; CurPos >= 0; CurPos-- )
		{
			var ElementId = this.Content[CurPos].GetSearchElementId( false, CurPos === StartPos, ContentPos, 1 );
			if ( null !== ElementId )
				return ElementId;
		}
	}

	return null;
};
Paragraph.prototype.AddSearchResult = function(nId, oStartPos, oEndPos, nType)
{
	if (!oStartPos || !oEndPos)
		return;

	var oSearchResult = new AscCommonWord.CParagraphSearchElement(oStartPos, oEndPos, nType, nId);
	this.SearchResults[nId] = oSearchResult;
	oSearchResult.RegisterClass(true, this);
	oSearchResult.RegisterClass(false, this);

	this.Content[oStartPos.Get(0)].AddSearchResult(oSearchResult, true, oStartPos, 1);
	this.Content[oEndPos.Get(0)].AddSearchResult(oSearchResult, false, oEndPos, 1);
};
Paragraph.prototype.ClearSearchResults = function()
{
	for (var Id in this.SearchResults)
	{
		var SearchResult = this.SearchResults[Id];

		for (var Pos = 1, ClassesCount = SearchResult.ClassesS.length; Pos < ClassesCount; Pos++)
		{
			SearchResult.ClassesS[Pos].ClearSearchResults();
		}

		for (var Pos = 1, ClassesCount = SearchResult.ClassesE.length; Pos < ClassesCount; Pos++)
		{
			SearchResult.ClassesE[Pos].ClearSearchResults();
		}
	}

	this.SearchResults = {};
};
Paragraph.prototype.RemoveSearchResult = function(Id)
{
	var oSearchResult = this.SearchResults[Id];
	if (oSearchResult)
	{
		var ClassesCount = oSearchResult.ClassesS.length;
		for (var Pos = 1; Pos < ClassesCount; Pos++)
		{
			oSearchResult.ClassesS[Pos].RemoveSearchResult(oSearchResult);
		}

		var ClassesCount = oSearchResult.ClassesE.length;
		for (var Pos = 1; Pos < ClassesCount; Pos++)
		{
			oSearchResult.ClassesE[Pos].RemoveSearchResult(oSearchResult);
		}

		delete this.SearchResults[Id];
	}
};
Paragraph.prototype.GetTextAroundSearchResult = function(nId)
{
	if (!this.SearchResults[nId])
		return null;

	const nMaxLen = 100;

	let oStartPos = this.SearchResults[nId].StartPos;
	let oEndPos   = this.SearchResults[nId].EndPos;

	let oState = this.SaveSelectionState();

	this.Selection.Use   = true;
	this.Selection.Start = false;
	this.SetSelectionContentPos(oStartPos, oEndPos);
	let sTargetText = this.GetSelectedText(false, {Numbering : false});

	this.LoadSelectionState(oState);

	let result = ["", "", ""];
	if (sTargetText.length >= nMaxLen)
	{
		result[1] = sTargetText.substr(0, nMaxLen - 1) + "...";
	}
	else
	{
		let nExtraCount = nMaxLen - sTargetText.length;
		let oRunElementsAfter  = new CParagraphRunElements(oEndPos, nExtraCount, [para_Text, para_Space, para_Tab]);
		let oRunElementsBefore = new CParagraphRunElements(oStartPos, nExtraCount, [para_Text, para_Space, para_Tab]);

		this.GetNextRunElements(oRunElementsAfter);
		this.GetPrevRunElements(oRunElementsBefore);

		var nExtraCount_2 = (nExtraCount / 2) | 0;

		let arrAfter  = oRunElementsAfter.GetElements();
		let arrBefore = oRunElementsBefore.GetElements();

		let nBeforeCount = arrBefore.length;
		let nAfterCount  = arrAfter.length;
		if (nBeforeCount >= nExtraCount_2 && nAfterCount >= nExtraCount_2)
		{
			nBeforeCount = nExtraCount_2;
			nAfterCount  = nExtraCount_2;
		}
		else if (nBeforeCount < nExtraCount_2)
		{
			nAfterCount = Math.min(arrAfter.length, nExtraCount - arrBefore.length);
		}
		else if (nAfterCount < nExtraCount_2)
		{
			nBeforeCount = Math.min(arrBefore.length, nExtraCount - arrAfter.length);
		}
		
		result[0] = "";
		for (let nPos = nBeforeCount - 1;  nPos >= 0; --nPos)
		{
			let oItem = arrBefore[nPos];
			result[0] += para_Text === oItem.Type ? String.fromCodePoint(oItem.Value) : " ";
		}

		result[1] = sTargetText;
		
		result[2] = "";
		for (let nPos = 0; nPos < nAfterCount; ++nPos)
		{
			let oItem = arrAfter[nPos];
			result[2] += para_Text === oItem.Type ? String.fromCodePoint(oItem.Value) : " ";
		}
	}

	return result;
};
//----------------------------------------------------------------------------------------------------------------------
Paragraph.prototype.Get_SectionPr = function()
{
	return this.SectPr;
};
Paragraph.prototype.Set_SectionPr = function(sectPr, update)
{
	let logicDocument = this.GetLogicDocument();
	if (logicDocument
		&& logicDocument !== this.GetTopDocumentContent()
		&& true !== this.LogicDocument.ForceCopySectPr)
		return;
	
	if (sectPr === this.SectPr)
		return;
	
	let oldSectPr = this.SectPr;
	this.SectPr   = sectPr;
	
	AscCommon.History.Add(new CChangesParagraphSectPr(this, oldSectPr, sectPr));
	
	if (false !== update)
		this.UpdateSectionInfo(oldSectPr, true);
	
	// TODO: Once we get rid of ParaEnd, rework here
	let paraEndRun = this.GetParaEndRun();
	if (paraEndRun)
		paraEndRun.RecalcMeasure();
};
/**
 * Update the information about the given section
 * @param prevSectPr {AscWord.SectPr} - If not set, it means a new section is being added
 * @param checkHdrFtr {boolean} - Whether to check headers/footers when deleting a section
 */
Paragraph.prototype.UpdateSectionInfo = function(prevSectPr, checkHdrFtr)
{
	if (prevSectPr === this.SectPr)
		return;
	
	let logicDocument = this.GetLogicDocument();
	if (!logicDocument
		|| !logicDocument.IsDocumentEditor()
		|| !this.IsUseInDocument()
		|| this.IsTableCellContent()
		|| this.GetTopDocumentContent() !== logicDocument)
		return;
	
	logicDocument.GetSections().UpdateSection(this, prevSectPr, checkHdrFtr);
};
Paragraph.prototype.SetSectionPr = function(sectPr, isUpdate)
{
	return this.Set_SectionPr(sectPr, isUpdate);
};
Paragraph.prototype.RemoveSectionPr = function(isUpdate)
{
	return this.Set_SectionPr(undefined, isUpdate);
};
Paragraph.prototype.GetLastRangeVisibleBounds = function()
{
	var CurLine = this.Lines.length - 1;
	var CurPage = this.Pages.length - 1;

	var Line        = this.Lines[CurLine];
	var RangesCount = Line.Ranges.length;

	var RangeW = new CParagraphRangeVisibleWidth();

	var CurRange = 0;
	for (; CurRange < RangesCount; CurRange++)
	{
		var Range    = Line.Ranges[CurRange];
		var StartPos = Range.StartPos;
		var EndPos   = Range.EndPos;

		RangeW.W   = 0;
		RangeW.End = false;

		if (true === this.Numbering.checkRange(CurRange, CurLine))
			RangeW.W += this.Numbering.WidthVisible;

		for (var Pos = StartPos; Pos <= EndPos; Pos++)
		{
			var Item = this.Content[Pos];
			Item.Get_Range_VisibleWidth(RangeW, CurLine, CurRange);
		}

		if (true === RangeW.End || CurRange === RangesCount - 1)
			break;
	}

	// Determine the position and height of the line
	var Y      = this.Pages[CurPage].Y + this.Lines[CurLine].Top;
	var H      = this.Lines[CurLine].Bottom - this.Lines[CurLine].Top;
	var X      = this.Lines[CurLine].Ranges[CurRange].XVisible;
	var W      = RangeW.W;
	var B      = this.Lines[CurLine].Y - this.Lines[CurLine].Top;
	var XLimit = this.Pages[CurPage].XLimit - this.Get_CompiledPr2(false).ParaPr.Ind.Right

	return {X : X, Y : Y, W : W, H : H, BaseLine : B, XLimit : XLimit};
};
Paragraph.prototype.FindNextFillingForm = function(isNext, isCurrent, isStart)
{
	var nCurPos = this.Selection.Use === true ? this.Selection.StartPos : this.CurPos.ContentPos;

	var nStartPos = 0, nEndPos = 0;
	if (isCurrent)
	{
		if (isStart)
		{
			nStartPos = nCurPos;
			nEndPos   = isNext ? this.Content.length - 1 : 0;
		}
		else
		{
			nStartPos = isNext ? 0 : this.Content.length - 1;
			nEndPos   = nCurPos;
		}
	}
	else
	{
		if (isNext)
		{
			nStartPos = 0;
			nEndPos   = this.Content.length - 1;
		}
		else
		{
			nStartPos = this.Content.length - 1;
			nEndPos   = 0;
		}
	}

	if (isNext)
	{
		for (var nIndex = nStartPos; nIndex <= nEndPos; ++nIndex)
		{
			if (this.Content[nIndex].FindNextFillingForm)
			{
				var oRes = this.Content[nIndex].FindNextFillingForm(true, isCurrent && nIndex === nCurPos ? true : false, isStart);
				if (oRes)
					return oRes;
			}
		}
	}
	else
	{
		for (var nIndex = nStartPos; nIndex >= nEndPos; --nIndex)
		{
			if (this.Content[nIndex].FindNextFillingForm)
			{
				var oRes = this.Content[nIndex].FindNextFillingForm(false, isCurrent && nIndex === nCurPos ? true : false, isStart);
				if (oRes)
					return oRes;
			}
		}
	}

	return null;
};
//----------------------------------------------------------------------------------------------------------------------
Paragraph.prototype.private_ResetSelection = function()
{
    this.Selection.StartPos       = 0;
    this.Selection.EndPos         = 0;
    this.Selection.StartManually  = false;
    this.Selection.EndManually    = false;
	this.Selection.StartBehindEnd = false;

    this.CurPos.ContentPos  = 0;
};
Paragraph.prototype.private_CorrectCurPosRangeLine = function()
{
    if (-1 !== this.CurPos.Line)
        return;

    // In this function we pick a suitable physical location for the cursor, if the logical location
    // implies several physical positions (for example the start/end of a line or falling between wrappings).
    var ParaCurPos = this.Get_ParaContentPos(false, false);

    var Ranges = this.Get_RangesByPos(ParaCurPos);

    this.CurPos.Line  = -1;
    this.CurPos.Range = -1;

    for (var Index = 0, Count = Ranges.length; Index < Count; Index++)
    {
        var RangeIndex = Ranges[Index].Range;
        var LineIndex  = Ranges[Index].Line;

        if (undefined !== this.Lines[LineIndex] && undefined !== this.Lines[LineIndex].Ranges[RangeIndex])
        {
            var Range = this.Lines[LineIndex].Ranges[RangeIndex];
            if (Range.W > 0)
            {
                this.CurPos.Line = LineIndex;
                this.CurPos.Range = RangeIndex;
                break;
            }
        }
    }
};
/**
 * Get the array of segments into which the given position falls. There may be more than 1, for example,
 * at the place of a line break.
 * @param ContentPos - the given position
 * @returns array of segments
 */
Paragraph.prototype.Get_RangesByPos = function(ContentPos)
{
    var Run = this.Get_ElementByPos(ContentPos);

    if (null === Run || para_Run !== Run.Type)
        return [];

    return Run.Get_RangesByPos(ContentPos.Get(ContentPos.Depth - 1));
};
/**
 * Get the element at the given position
 * @param ContentPos - the given position
 * @returns reference to the element
 */
Paragraph.prototype.Get_ElementByPos = function(ContentPos)
{
    if (ContentPos.Depth < 1)
        return this;

    var CurPos = ContentPos.Get(0);
    return this.Content[CurPos].Get_ElementByPos(ContentPos, 1);
};
Paragraph.prototype.GetElementByPos = function(oParaContentPos)
{
	return this.Get_ElementByPos(oParaContentPos);
};
Paragraph.prototype.private_RecalculateTextMetrics = function(TextMetrics)
{
    for (var Index = 0, Count = this.Content.length; Index < Count; Index++)
    {
        // TODO: For now this function is implemented only in runs, it needs to be implemented in all other classes
        if (this.Content[Index].Recalculate_Measure2)
            this.Content[Index].Recalculate_Measure2(TextMetrics);
    }
};
Paragraph.prototype.getPageByLine = function(CurLine)
{
    var CurPage = 0;
    var PagesCount = this.Pages.length;
    for (; CurPage < PagesCount; CurPage++)
    {
        if (CurLine >= this.Pages[CurPage].StartLine && CurLine <= this.Pages[CurPage].EndLine)
            break;
    }

    return Math.min(PagesCount - 1, CurPage);
};
Paragraph.prototype.CompareDrawingsLogicPositions = function(CompareObject)
{
    var Run1 = this.Get_DrawingObjectRun(CompareObject.Drawing1.Get_Id());
    var Run2 = this.Get_DrawingObjectRun(CompareObject.Drawing2.Get_Id());

    if (Run1 && !Run2)
        CompareObject.Result = 1;
    else if (Run2 && !Run1)
        CompareObject.Result = -1;
    else if (Run1 && Run2)
    {
        var RunPos1 = this.Get_PosByElement(Run1);
        var RunPos2 = this.Get_PosByElement(Run2);

        var Result = RunPos2.Compare(RunPos1);

        if (0 !== Result)
            CompareObject.Result = Result;
        else
        {
            Run1.CompareDrawingsLogicPositions(CompareObject);
        }
    }
};
Paragraph.prototype.StartSelectionFromCurPos = function()
{
	var ContentPos = this.Get_ParaContentPos(false, false);

	this.Selection.Use            = true;
	this.Selection.Start          = false;
	this.Selection.StartManually  = true;
	this.Selection.EndManually    = true;
	this.Selection.StartBehindEnd = false;
	this.Set_SelectionContentPos(ContentPos, ContentPos);
};
/**
 *  Returns an AscWord.CParagraphContentPos object by the given ParaDrawing Id, if the object
 *  is not found, null is returned.
 */
Paragraph.prototype.GetPosByDrawing = function(Id)
{
    var ContentPos = new AscWord.CParagraphContentPos();

    var ContentLen = this.Content.length;

    var bFind = false;
    for (var CurPos = 0; CurPos < ContentLen; CurPos++)
    {
        var Element = this.Content[CurPos];
        ContentPos.Update(CurPos, 0);

        if (true === Element.GetPosByDrawing(Id, ContentPos, 1))
        {
            bFind = true;
            break;
        }
    }

    if (false === bFind || ContentPos.Depth <= 0)
        return null;

    return ContentPos;
};
Paragraph.prototype.GetStyleFromFormatting = function()
{
    // Get the settings of the first run that fell into the selection
    var TextPr = null;
    var CurPos = 0;
    if (true === this.Selection.Use)
    {
        var StartPos = this.Selection.StartPos > this.Selection.EndPos ? this.Selection.EndPos : this.Selection.StartPos;
        var EndPos   = this.Selection.StartPos > this.Selection.EndPos ? this.Selection.StartPos : this.Selection.EndPos;

        for (CurPos = StartPos; CurPos < EndPos; ++CurPos)
        {
            if (true !== this.Content[CurPos].IsSelectionEmpty())
                break;
        }
    }
    else
    {
        CurPos = this.CurPos.ContentPos;
    }
    TextPr = this.Content[CurPos].Get_FirstTextPr();

    // HighLight is not added to the style
    if (undefined !== TextPr.HighLight)
    {
        TextPr = TextPr.Copy();
        TextPr.HighLight = undefined;
    }

    // We create a paragraph style and a run style, link them and return the paragraph style.
    var oParaStyle = new asc_CStyle();
    oParaStyle.put_Type(styletype_Paragraph);
    oParaStyle.fill_ParaPr(this.Pr);

    var oStyles = this.Parent.Get_Styles();
    var oPStyle = oStyles.Get(this.Pr.PStyle);
    if (null !== oPStyle)
    {
        oParaStyle.put_BasedOn(oPStyle.Get_Name());
        var oPNextStyle = oStyles.Get(oPStyle.Get_Next());
        if (null !== oPNextStyle)
            oParaStyle.put_Next(oPNextStyle.Get_Name());
    }
    else
	{
		var oDefStyle = oStyles.Get(oStyles.GetDefaultParagraph());
		if (oDefStyle)
			oParaStyle.put_BasedOn(oDefStyle.GetName());
	}
    oParaStyle.fill_TextPr(TextPr);

    var oRunStyle = new asc_CStyle();
    oRunStyle.put_Type(styletype_Character);
    oRunStyle.fill_TextPr(TextPr);
    var oRStyle = oStyles.Get(TextPr.RStyle);
    if (null !== oRStyle)
    {

        oRunStyle.put_BasedOn(oRStyle.Get_Name());
        var oRNextStyle = oStyles.Get(oRStyle.Get_Next());
        if (null !== oRNextStyle)
            oRunStyle.put_Next(oRNextStyle.Get_Name());
    }

    // Link the styles
    oParaStyle.put_Link(oRunStyle);
    oRunStyle.put_Link(oParaStyle);

    return oParaStyle;
};
Paragraph.prototype.private_AddCollPrChange = function(Color)
{
    this.CollPrChange = Color;
    AscCommon.CollaborativeEditing.Add_ChangedClass(this);
};
Paragraph.prototype.private_GetCollPrChange = function()
{
    return this.CollPrChange;
};
Paragraph.prototype.Clear_CollaborativeMarks = function()
{
    this.CollPrChange = false;
};
Paragraph.prototype.HavePrChange = function()
{
    return this.Pr.HavePrChange();
};
Paragraph.prototype.GetPrChangeNumPr = function()
{
	if (!this.HavePrChange())
		return null;

	var oPrevNumPr = this.Pr.GetPrChangeNumPr();

	if (!oPrevNumPr && this.Pr.PrChange.PStyle)
	{
		var oStyles     = this.Parent.Get_Styles();
		var oTableStyle = this.Parent.Get_TableStyleForPara();
		var oShapeStyle = this.Parent.Get_ShapeStyleForPara();

		// Read the properties for the current style
		var oPr = oStyles.Get_Pr(this.Pr.PrChange.PStyle, styletype_Paragraph, oTableStyle, oShapeStyle);

		if (oPr.ParaPr.NumPr)
			oPrevNumPr = oPr.ParaPr.NumPr.Copy();
	}

	if (oPrevNumPr && undefined === oPrevNumPr.Lvl)
	{
		var oNumPr = this.GetNumPr();
		if (oNumPr)
			oPrevNumPr = new AscWord.NumPr(oPrevNumPr.NumId, oNumPr.Lvl);
	}

	return oPrevNumPr;
};
Paragraph.prototype.GetPrReviewColor = function()
{
    if (this.Pr.ReviewInfo)
        return this.Pr.ReviewInfo.Get_Color();

    return REVIEW_COLOR;
};
Paragraph.prototype.AcceptPrChange = function()
{
    this.RemovePrChange();
};
Paragraph.prototype.RejectPrChange = function()
{
    if (true === this.HavePrChange())
    {
        this.Set_Pr(this.Pr.PrChange);
    }
};
Paragraph.prototype.AddPrChange = function()
{
    if (false === this.HavePrChange())
    {
        this.Pr.AddPrChange();
		AscCommon.History.Add(new CChangesParagraphPrChange(this,
			{
				PrChange   : undefined,
				ReviewInfo : undefined
			},
			{
				PrChange   : this.Pr.PrChange,
				ReviewInfo : this.Pr.ReviewInfo
			}));
        this.updateTrackRevisions();
    }
};
Paragraph.prototype.SetPrChange = function(PrChange, ReviewInfo)
{
	AscCommon.History.Add(new CChangesParagraphPrChange(this,
		{
			PrChange   : this.Pr.PrChange,
			ReviewInfo : this.Pr.ReviewInfo ? this.Pr.ReviewInfo.Copy() : undefined
		},
		{
			PrChange   : PrChange,
			ReviewInfo : ReviewInfo ? ReviewInfo.Copy() : undefined
		}));
    this.Pr.SetPrChange(PrChange, ReviewInfo);
    this.updateTrackRevisions();
};
Paragraph.prototype.SetPStyleToPrChange = function(styleId)
{
	this.private_AddPrChange();
	if (!this.HavePrChange())
		return;
	
	let prChange   = this.Pr.PrChange.Copy();
	let reviewInfo = this.Pr.ReviewInfo ? this.Pr.ReviewInfo.Copy() : undefined;
	prChange.SetPStyle(styleId);
	
	this.SetPrChange(prChange, reviewInfo);
};
Paragraph.prototype.SetNumPrToPrChange = function(numId, iLvl)
{
	this.private_AddPrChange();
	if (!this.HavePrChange())
		return;
	
	let prChange   = this.Pr.PrChange.Copy();
	let reviewInfo = this.Pr.ReviewInfo ? this.Pr.ReviewInfo.Copy() : undefined;
	prChange.NumPr = new AscWord.NumPr(numId, iLvl);
	
	this.SetPrChange(prChange, reviewInfo);
};
Paragraph.prototype.RemovePrChange = function()
{
    if (true === this.HavePrChange())
    {
		AscCommon.History.Add(new CChangesParagraphPrChange(this,
			{
				PrChange   : this.Pr.PrChange,
				ReviewInfo : this.Pr.ReviewInfo
			},
			{
				PrChange   : undefined,
				ReviewInfo : undefined
			}));
        this.Pr.RemovePrChange();
        this.updateTrackRevisions();
    }
};
Paragraph.prototype.private_AddPrChange = function()
{
    if (this.LogicDocument && true === this.LogicDocument.IsTrackRevisions() && true !== this.HavePrChange())
        this.AddPrChange();
};
Paragraph.prototype.SetReviewType = function(nType)
{
	this.GetParaEndRun().SetReviewType(nType);
};
Paragraph.prototype.GetReviewType = function()
{
	return this.GetParaEndRun().GetReviewType();
};
/**
 * Whether the editable final view is on (tracked changes are kept, but not marked)
 * @returns {boolean}
 */
Paragraph.prototype.IsReviewMarkupHidden = function()
{
	let logicDocument = this.LogicDocument;
	return !!(logicDocument && logicDocument.IsHideMarkupInReview && logicDocument.IsHideMarkupInReview());
};
/**
 * In the editable final view a paragraph is hidden completely when its paragraph mark is deleted and all its text
 * is hidden deleted text (as in Word). The last paragraph of a document, cell or text box always stays.
 * @returns {boolean}
 */
Paragraph.prototype.IsHiddenInReview = function()
{
	if (!this.IsReviewMarkupHidden())
		return false;

	if (reviewtype_Remove !== this.GetReviewType())
		return false;

	let parent = this.Parent;
	if (!parent || !parent.Content || parent.Content[parent.Content.length - 1] === this)
		return false;

	let isVisible = false;
	this.CheckRunContent(function(run)
	{
		if (run.Content.length && !run.IsHiddenInReview())
			isVisible = true;
		return isVisible;
	});
	return !isVisible;
};
Paragraph.prototype.GetReviewInfo = function()
{
	return this.GetParaEndRun().GetReviewInfo();
};
Paragraph.prototype.GetReviewMoveType = function()
{
	return this.GetParaEndRun().GetReviewMoveType();
};
Paragraph.prototype.GetReviewColor = function()
{
	return this.GetParaEndRun().GetReviewColor();
};
Paragraph.prototype.SetReviewTypeWithInfo = function(nType, oInfo)
{
	this.GetParaEndRun().SetReviewTypeWithInfo(nType, oInfo);
};
/**
 * Return the run that contains the paragraph end mark
 * @returns {ParaRun}
 */
Paragraph.prototype.GetParaEndRun = function()
{
    return this.Content[this.Content.length - 1];
};
Paragraph.prototype.IsTrackRevisions = function()
{
    if (this.LogicDocument)
        return this.LogicDocument.IsTrackRevisions();

    return false;
};
/**
 * Get the section that contains the given paragraph
 * @returns  {?AscWord.SectPr}
 */
Paragraph.prototype.GetDocumentSectPr = function()
{
	return this.Get_SectPr();
};
Paragraph.prototype.GetAllSectPrParagraphs = function(paragraphs)
{
	if (!paragraphs)
		paragraphs = [];
	
	if (this.Get_SectionPr())
		paragraphs.push(this);
	
	return paragraphs;
};
Paragraph.prototype.CheckRevisionsChanges = function(oRevisionsManager)
{
	var sParaId = this.GetId();

	var oChange, oStartPos, oEndPos;
	if (true === this.HavePrChange())
	{
		oStartPos = this.Get_StartPos();
		oEndPos   = this.Get_EndPos(true);

		oChange = new CRevisionsChange();
		oChange.SetElement(this);
		oChange.SetStartPos(oStartPos);
		oChange.SetEndPos(oEndPos);
		oChange.SetType(c_oAscRevisionsChangeType.ParaPr);
		oChange.SetValue(this.Pr.GetDiffPrChange());
		oChange.SetUserId(this.Pr.ReviewInfo.GetUserId());
		oChange.SetUserName(this.Pr.ReviewInfo.GetUserName());
		oChange.SetDateTime(this.Pr.ReviewInfo.GetDateTime());
		oRevisionsManager.AddChange(sParaId, oChange);
	}

	var oChecker    = new CParagraphRevisionsChangesChecker(this, oRevisionsManager);
	var oContentPos = new AscWord.CParagraphContentPos();
	for (var nCurPos = 0, nCount = this.Content.length; nCurPos < nCount; ++nCurPos)
	{
		if (nCurPos === nCount - 1)
			oChecker.SetParaEndRun();

		oContentPos.Update(nCurPos, 0);
		this.Content[nCurPos].CheckRevisionsChanges(oChecker, oContentPos, 1);
	}

	oChecker.FlushAddRemoveChange();
	oChecker.FlushTextPrChange();

	var nReviewType = this.GetReviewType();
	var oReviewInfo = this.GetReviewInfo();

	if (reviewtype_Common !== nReviewType)
	{
		oStartPos = this.Get_EndPos(false);
		oEndPos   = this.Get_EndPos(true);

		oChange = new CRevisionsChange();
		oChange.SetElement(this);
		oChange.SetStartPos(oStartPos);
		oChange.SetEndPos(oEndPos);
		oChange.SetMoveType(this.GetReviewMoveType());
		oChange.SetType(reviewtype_Add === nReviewType ? c_oAscRevisionsChangeType.ParaAdd : c_oAscRevisionsChangeType.ParaRem);
		oChange.SetUserId(oReviewInfo.GetUserId());
		oChange.SetUserName(oReviewInfo.GetUserName());
		oChange.SetDateTime(oReviewInfo.GetDateTime());
		oRevisionsManager.AddChange(sParaId, oChange);
	}

	var oEndRun = this.GetParaEndRun();
	for (var nPos = 0, nCount = oEndRun.Content.length; nPos < nCount; ++nPos)
	{
		var oItem = oEndRun.Content[nPos];
		if (para_RevisionMove === oItem.GetType())
		{
			oChecker.AddReviewMoveMark(oItem, this.Get_EndPos(true));
		}
	}
};
Paragraph.prototype.private_UpdateTrackRevisionOnChangeParaPr = function(bUpdateInfo)
{
    if (true === this.HavePrChange())
    {
        this.updateTrackRevisions();

        if (true === bUpdateInfo && this.LogicDocument && true === this.LogicDocument.IsTrackRevisions())
        {
            var OldReviewInfo = this.Pr.ReviewInfo.Copy();
            this.Pr.ReviewInfo.Update();
            AscCommon.History.Add(new CChangesParagraphPrReviewInfo(this, OldReviewInfo, this.Pr.ReviewInfo.Copy()));
        }
    }
};
Paragraph.prototype.UpdateDocumentOutline = function()
{
	if (!this.bFromDocument || !this.LogicDocument || !this.Parent)
		return;


	var isCheck = true;
	var oParent = this.Parent;
	while (oParent)
	{
		if (oParent === this.LogicDocument)
		{
			break;
		}
		else if (oParent.IsBlockLevelSdtContent())
		{
			oParent = oParent.Parent.Parent;
		}
		else
		{
			isCheck = false;
			break;
		}
	}

	if (isCheck)
	{
		var oDocumentOutline = this.LogicDocument.GetDocumentOutline();
		if (oDocumentOutline && oDocumentOutline.IsUse())
			oDocumentOutline.CheckParagraph(this);
	}
};
Paragraph.prototype.AcceptRevisionChanges = function(Type, bAll)
{
	var oTrackManager = this.LogicDocument ? this.LogicDocument.GetTrackRevisionsManager() : null;
	var oProcessMove  = oTrackManager ? oTrackManager.GetProcessTrackMove() : null;

    if (true === this.Selection.Use || true === bAll)
    {
        var StartPos = this.Selection.StartPos;
        var EndPos   = this.Selection.EndPos;
        if (StartPos > EndPos)
        {
            StartPos = this.Selection.EndPos;
            EndPos   = this.Selection.StartPos;
        }

        if (true === bAll)
        {
            StartPos = 0;
            EndPos   = this.Content.length - 1;
        }

        // TODO: Once we rework ParaEnd, rework here
        if (EndPos >= this.Content.length - 1)
        {
            EndPos = this.Content.length - 2;
            if (true === bAll || undefined === Type || c_oAscRevisionsChangeType.TextPr === Type)
                this.Content[this.Content.length - 1].AcceptPrChange();
        }

        if (this.IsSelectionToEnd())
		{
			if (oTrackManager && oTrackManager.GetProcessTrackMove() && c_oAscRevisionsChangeType.MoveMark === Type)
			{
				var oParaEndRun = this.GetParaEndRun();
				oParaEndRun.RemoveTrackMoveMarks(oTrackManager);
			}
			else if (c_oAscRevisionsChangeType.MoveMarkRemove === Type)
			{
				var oParaEndRun = this.GetParaEndRun();
				oParaEndRun.RemoveReviewMoveType();
			}
		}

		// We start from the end, because while this function runs, the number of elements may change
        for (var nCurPos = EndPos; nCurPos >= StartPos; --nCurPos)
		{
			var oItem = this.Content[nCurPos];
			if (c_oAscRevisionsChangeType.MoveMark === Type
				&& para_RevisionMove === oItem.Type
				&& oProcessMove)
			{
				if (oItem.GetMarkId() === oProcessMove.GetMoveId())
				{
					if (oItem.IsFrom() === oProcessMove.IsFrom())
						this.RemoveFromContent(nCurPos, 1);
				}
				else
				{
					oProcessMove.RegisterOtherMove(oItem.GetMarkId());
				}
			}
			else if (oItem.AcceptRevisionChanges)
			{
				oItem.AcceptRevisionChanges(Type, bAll);
			}
		}

		if (c_oAscRevisionsChangeType.MoveMarkRemove !== Type)
		{
			this.Correct_Content();
			this.Correct_ContentPos(false);
			this.updateTrackRevisions();
		}
    }
};
Paragraph.prototype.RejectRevisionChanges = function(Type, bAll)
{
	var oTrackManager = this.LogicDocument ? this.LogicDocument.GetTrackRevisionsManager() : null;
	var oProcessMove  = oTrackManager ? oTrackManager.GetProcessTrackMove() : null;

	if (true === this.Selection.Use || true === bAll)
	{
		var StartPos = this.Selection.StartPos;
		var EndPos   = this.Selection.EndPos;
		if (StartPos > EndPos)
		{
			StartPos = this.Selection.EndPos;
			EndPos   = this.Selection.StartPos;
		}

		if (true === bAll)
		{
			StartPos = 0;
			EndPos   = this.Content.length - 1;
		}

		// TODO: Once we rework ParaEnd, rework here
		if (EndPos >= this.Content.length - 1)
		{
			EndPos = this.Content.length - 2;
			if (true === bAll || undefined === Type || c_oAscRevisionsChangeType.TextPr === Type)
				this.Content[this.Content.length - 1].RejectPrChange();
		}

		if (oTrackManager && oTrackManager.GetProcessTrackMove() && c_oAscRevisionsChangeType.MoveMark === Type && this.IsSelectionToEnd())
		{
			var oParaEndRun = this.GetParaEndRun();
			oParaEndRun.RemoveTrackMoveMarks(oTrackManager);
		}

		// We start from the end, because while this function runs, the number of elements may change
		for (var nCurPos = EndPos; nCurPos >= StartPos; --nCurPos)
		{
			var oItem = this.Content[nCurPos];
			if (c_oAscRevisionsChangeType.MoveMark === Type
				&& para_RevisionMove === oItem.Type
				&& oProcessMove)
			{
				if (oItem.GetMarkId() === oProcessMove.GetMoveId())
				{
					if (oItem.IsFrom() === oProcessMove.IsFrom())
						this.RemoveFromContent(nCurPos, 1);
				}
				else
				{
					oProcessMove.RegisterOtherMove(oItem.GetMarkId());
				}
			}
			else if (oItem.RejectRevisionChanges)
			{
				oItem.RejectRevisionChanges(Type, bAll);
			}
		}

		this.Correct_Content();
		this.Correct_ContentPos(false);
		this.updateTrackRevisions();
	}
};
Paragraph.prototype.GetRevisionsChangeElement = function(SearchEngine)
{
    if (true === SearchEngine.IsFound())
        return;

    var Direction = SearchEngine.GetDirection();
    if (Direction > 0)
    {
        var DrawingObjects = this.GetAllDrawingObjects();
        for (var DrawingIndex = 0, Count = DrawingObjects.length; DrawingIndex < Count; DrawingIndex++)
        {
            DrawingObjects[DrawingIndex].GetRevisionsChangeElement(SearchEngine);
            if (true === SearchEngine.IsFound())
                return;
        }
    }

    if (true !== SearchEngine.IsCurrentFound())
    {
        if (this === SearchEngine.GetCurrentElement())
            SearchEngine.SetCurrentFound();
    }
    else
    {
        SearchEngine.SetFoundedElement(this);
    }

    if (Direction < 0 && true !== SearchEngine.IsFound())
    {
        var DrawingObjects = this.GetAllDrawingObjects();
        for (var DrawingIndex = DrawingObjects.length - 1; DrawingIndex >= 0; DrawingIndex--)
        {
            DrawingObjects[DrawingIndex].GetRevisionsChangeElement(SearchEngine);
            if (true === SearchEngine.IsFound())
                return;
        }
    }
};
Paragraph.prototype.IsSelectedAll = function()
{
    var bStart = this.IsSelectionFromStart();
    var bEnd   = this.Selection_CheckParaEnd();

    return ((true === bStart && true === bEnd) || true === this.ApplyToAll ? true : false);
};
Paragraph.prototype.GetContentPosition = function(bSelection, bStart, PosArray)
{
    if (!PosArray)
        PosArray = [];

    var Index = PosArray.length;

    var ParaContentPos = this.Get_ParaContentPos(bSelection, bStart);

    var Depth = ParaContentPos.GetDepth();
    while (Depth > 0)
    {
        var Pos = ParaContentPos.Get(Depth);
        ParaContentPos.DecreaseDepth(1);
        var Class = this.Get_ElementByPos(ParaContentPos);
        Depth--;

        PosArray.splice(Index, 0, {Class : Class, Position : Pos});
    }

    PosArray.splice(Index, 0, {Class : this, Position : ParaContentPos.Get(0)});
    return PosArray;
};
Paragraph.prototype.SetContentSelection = function(StartDocPos, EndDocPos, Depth, StartFlag, EndFlag)
{
    if ((0 === StartFlag && (!StartDocPos[Depth] || this !== StartDocPos[Depth].Class)) || (0 === EndFlag && (!EndDocPos[Depth] || this !== EndDocPos[Depth].Class)))
        return;

    var StartPos = 0, EndPos = 0;
    switch (StartFlag)
    {
        case 0 : StartPos = StartDocPos[Depth].Position; break;
        case 1 : StartPos = 0; break;
        case -1: StartPos = this.Content.length - 1; break;
    }

    switch (EndFlag)
    {
        case 0 : EndPos = EndDocPos[Depth].Position; break;
        case 1 : EndPos = 0; break;
        case -1: EndPos = this.Content.length - 1; break;
    }

    var _StartDocPos = StartDocPos, _StartFlag = StartFlag;
    if (null !== StartDocPos && true === StartDocPos[Depth].Deleted)
    {
        if (StartPos < this.Content.length)
        {
            _StartDocPos = null;
            _StartFlag = 1;
        }
        else if (StartPos > 0)
        {
            StartPos--;
            _StartDocPos = null;
            _StartFlag = -1;
        }
        else
        {
            // This should not happen
            return;
        }
    }

    var _EndDocPos = EndDocPos, _EndFlag = EndFlag;
    if (null !== EndDocPos && true === EndDocPos[Depth].Deleted)
    {
        if (EndPos < this.Content.length)
        {
            _EndDocPos = null;
            _EndFlag = 1;
        }
        else if (EndPos > 0)
        {
            EndPos--;
            _EndDocPos = null;
            _EndFlag = -1;
        }
        else
        {
            // This should not happen
            return;
        }
    }

    if (this.IsInFixedForm())
	{
		var nFormPos = -1;
		for (var nIndex = 0, nCount = this.Content.length; nIndex < nCount; ++nIndex)
		{
			if (this.Content[nIndex] instanceof CInlineLevelSdt && this.Content[nIndex].IsForm())
			{
				nFormPos = nIndex;
				break;
			}
		}

		if (-1 !== nFormPos)
		{
			if (StartPos < nFormPos)
			{
				_StartDocPos = null;
				_StartFlag   = 1;
				StartPos     = nFormPos;
			}
			else if (StartPos > nFormPos)
			{
				_StartDocPos = null;
				_StartFlag   = -1;
				StartPos     = nFormPos;
			}

			if (EndPos < nFormPos)
			{
				_EndDocPos = null;
				_EndFlag   = 1;
				EndPos     = nFormPos;

			}
			else if (EndPos > nFormPos)
			{
				_EndDocPos = null;
				_EndFlag   = -1;
				EndPos     = nFormPos;
			}
		}
	}

	this.Selection.Use      = true;
	this.Selection.StartPos = StartPos;
	this.Selection.EndPos   = EndPos;

	if (StartPos !== EndPos)
    {
        if (this.Content[StartPos] && this.Content[StartPos].SetContentSelection)
        this.Content[StartPos].SetContentSelection(_StartDocPos, null, Depth + 1, _StartFlag, StartPos > EndPos ? 1 : -1);

        if (this.Content[EndPos] && this.Content[EndPos].SetContentSelection)
        this.Content[EndPos].SetContentSelection(null, _EndDocPos, Depth + 1, StartPos > EndPos ? -1 : 1, _EndFlag);

        var _StartPos = StartPos;
        var _EndPos = EndPos;
        var Direction = 1;

        if (_StartPos > _EndPos)
        {
            _StartPos = EndPos;
            _EndPos = StartPos;
            Direction = -1;
        }

        for (var CurPos = _StartPos + 1; CurPos < _EndPos; CurPos++)
        {
            this.Content[CurPos].SelectAll(Direction);
        }
    }
    else
    {
        if (this.Content[StartPos] && this.Content[StartPos].SetContentSelection)
        this.Content[StartPos].SetContentSelection(_StartDocPos, _EndDocPos, Depth + 1, _StartFlag, _EndFlag);
    }
};
Paragraph.prototype.SetContentPosition = function(DocPos, Depth, Flag)
{
	if (!DocPos)
		return;

    if (0 === Flag && (!DocPos[Depth] || this !== DocPos[Depth].Class))
        return;

    var Pos = 0;
    switch (Flag)
    {
        case 0 : Pos = DocPos[Depth].Position; break;
        case 1 : Pos = 0; break;
        case -1: Pos = this.Content.length - 1; break;
    }

    var _DocPos = DocPos, _Flag = Flag;
    if (null !== DocPos && true === DocPos[Depth].Deleted)
    {
        if (Pos < this.Content.length)
        {
            _DocPos = null;
            _Flag = 1;
        }
        else if (Pos > 0)
        {
            Pos--;
            _DocPos = null;
            _Flag = -1;
        }
        else
        {
            // This should not happen
            return;
        }
    }

    // TODO: Once we sort out ParaEnd, fix here.
    if (Pos === this.Content.length - 1 && this.Content.length > 1)
	{
		Pos     = this.Content.length - 2;
		_Flag   = -1;
		_DocPos = null;
	}

	if (this.IsInFixedForm())
	{
		var nFormPos = -1;
		for (var nIndex = 0, nCount = this.Content.length; nIndex < nCount; ++nIndex)
		{
			if (this.Content[nIndex] instanceof CInlineLevelSdt && this.Content[nIndex].IsForm())
			{
				nFormPos = nIndex;
				break;
			}
		}

		if (-1 !== nFormPos)
		{
			if (Pos < nFormPos)
			{
				_DocPos = null;
				_Flag   = 1;
				Pos     = nFormPos;
			}
			else if (Pos > nFormPos)
			{
				_DocPos = null;
				_Flag   = -1;
				Pos     = nFormPos;
			}
		}
	}

    this.CurPos.ContentPos = Pos;
    if (this.Content[Pos] && this.Content[Pos].SetContentPosition)
    	this.Content[Pos].SetContentPosition(_DocPos, Depth + 1, _Flag);
    else
        this.Correct_ContentPos2();
};
Paragraph.prototype.Get_XYByContentPos = function(ContentPos)
{
	var ParaContentPos = this.Get_ParaContentPos(false, false);
	this.Set_ParaContentPos(ContentPos, true, -1, -1);
	var Result = this.Internal_Recalculate_CurPos(false, false, true);
	this.Set_ParaContentPos(ParaContentPos, true, this.CurPos.Line, this.CurPos.Range, false);
	return Result;
};
Paragraph.prototype.GetContentLength = function()
{
    return this.Content.length;
};
Paragraph.prototype.Get_PagesCount = function()
{
    return this.Pages.length;
};
Paragraph.prototype.GetPagesCount = function()
{
	return this.Pages.length;
};
Paragraph.prototype.getPageCount = function()
{
	return this.Pages.length;
};
Paragraph.prototype.IsEmptyPage = function(CurPage, bSkipEmptyLinesWithBreak)
{
    if (!this.Pages[CurPage] || this.Pages[CurPage].EndLine < this.Pages[CurPage].StartLine)
        return true;

    if (true === bSkipEmptyLinesWithBreak
		&& this.Pages[CurPage].EndLine === this.Pages[CurPage].StartLine
		&& this.Lines[this.Pages[CurPage].EndLine]
		&& this.Lines[this.Pages[CurPage].EndLine].Info & paralineinfo_Empty
		&& this.Lines[this.Pages[CurPage].EndLine].Info & paralineinfo_BreakPage)
    	return true;

    return false;
};
Paragraph.prototype.Check_FirstPage = function(CurPage, bSkipEmptyLinesWithBreak)
{
    if (true === this.IsEmptyPage(CurPage, bSkipEmptyLinesWithBreak))
        return false;

    return this.Check_EmptyPages(CurPage - 1, bSkipEmptyLinesWithBreak);
};
Paragraph.prototype.Check_EmptyPages = function(CurPage, bSkipEmptyLinesWithBreak)
{
    for (var _CurPage = CurPage; _CurPage >= 0; --_CurPage)
    {
        if (true !== this.IsEmptyPage(_CurPage, bSkipEmptyLinesWithBreak))
            return false;
    }

    return true;
};
Paragraph.prototype.Get_CurrentColumn = function(CurPage)
{
    this.Internal_Recalculate_CurPos(true, false, false);
    return this.GetAbsoluteColumn(this.CurPos.PagesPos);
};
Paragraph.prototype.private_RefreshNumbering = function(NumPr)
{
	let logicDocument = this.GetLogicDocument();
	let numberingCollection = logicDocument && logicDocument.IsDocumentEditor() ? logicDocument.GetNumberingCollection() : null;
	if (numberingCollection)
		numberingCollection.CheckParagraph(this);
	
    if (undefined === NumPr || null === NumPr)
        return;

    AscCommon.History.Add_RecalcNumPr(NumPr);
};
Paragraph.prototype.Get_NumberingPage = function()
{
    var ParaNum = this.Numbering;
    var NumberingRun = ParaNum.Run;

    if (null === NumberingRun)
        return -1;

    var NumLine = ParaNum.Line;
    for (var CurPage = 0, PagesCount = this.Pages.length; CurPage < PagesCount; ++CurPage)
    {
        if (NumLine >= this.Pages[CurPage].StartLine && NumLine <= this.Pages[CurPage].EndLine)
            return CurPage;
    }

    return -1;
};
Paragraph.prototype.Set_ParaPropsForVerticalTextInCell = function(isVerticalText)
{
    if (true === isVerticalText)
    {
        var Left  = (undefined === this.Pr.Ind.Left || this.Pr.Ind.Left < 0.001 ? 2 : undefined);
        var Right = (undefined === this.Pr.Ind.Right || this.Pr.Ind.Right < 0.001 ? 2 : undefined);

        this.Set_Ind({Left : Left, Right : Right}, false);
    }
    else
    {

        var Left  = (undefined !== this.Pr.Ind.Left && Math.abs(this.Pr.Ind.Left - 2) < 0.01 ? undefined : this.Pr.Ind.Left);
        var Right = (undefined !== this.Pr.Ind.Right && Math.abs(this.Pr.Ind.Right - 2) < 0.01 ? undefined : this.Pr.Ind.Right);
        var First = this.Pr.Ind.FirstLine;

        this.Set_Ind({Left : Left, Right : Right, FirstLine : First}, true);
    }
};
/**
 * Check whether the borders of two paragraphs with the given settings paraPr1, paraPr2 can be merged
 * @param paraPr1 {AscWord.CParaPr}
 * @param paraPr2 {AscWord.CParaPr}
 * @return {boolean}
 */
Paragraph.prototype.private_CompareBorderSettings = function(paraPr1, paraPr2)
{
	let l_1 = paraPr1.Bidi ? paraPr1.Ind.Right : Math.min(paraPr1.Ind.Left, paraPr1.Ind.Left + paraPr1.Ind.FirstLine);
	let r_1 = paraPr1.Bidi ? Math.min(paraPr1.Ind.Left, paraPr1.Ind.Left + paraPr1.Ind.FirstLine) : paraPr1.Ind.Right;

	let l_2 = paraPr2.Bidi ? paraPr2.Ind.Right : Math.min(paraPr2.Ind.Left, paraPr2.Ind.Left + paraPr2.Ind.FirstLine);
	let r_2 = paraPr2.Bidi ? Math.min(paraPr2.Ind.Left, paraPr2.Ind.Left + paraPr2.Ind.FirstLine) : paraPr2.Ind.Right;

	// For some reason Word does not compare the borders between paragraphs.
	return (Math.abs(l_1 - l_2) < AscWord.EPSILON
		&& Math.abs(r_1 - r_2) < AscWord.EPSILON
		&& paraPr1.Brd.Top.Compare(paraPr2.Brd.Top)
		&& paraPr1.Brd.Bottom.Compare(paraPr2.Brd.Bottom)
		&& paraPr1.Brd.Left.Compare(paraPr2.Brd.Left)
		&& paraPr1.Brd.Right.Compare(paraPr2.Brd.Right));
};
Paragraph.prototype.GetFootnotesList = function(oEngine)
{
	oEngine.SetCurrentParagraph(this);
	for (var nIndex = 0, nCount = this.Content.length; nIndex < nCount; ++nIndex)
	{
		if (this.Content[nIndex].GetFootnotesList)
			this.Content[nIndex].GetFootnotesList(oEngine);

		if (oEngine.IsRangeFull())
			return;
	}
};
Paragraph.prototype.GetAutoWidthForDropCap = function()
{
	if (this.Is_Empty())
	{
		var oEndRun = this.Content[this.Content.length - 1];
		if (!oEndRun || oEndRun.Type !== para_Run)
			return 0;

		var oParaEnd = oEndRun.GetParaEnd();
		if (!oParaEnd)
			return 0;

		return oParaEnd.GetWidthVisible();
	}
	else
	{
		if (this.Lines.length <= 0 || this.Lines[0].Ranges.length <= 0)
			return 0;

		return this.Lines[0].Ranges[0].W;
	}
};
Paragraph.prototype.GotoFootnoteRef = function(isNext, isCurrent, isStepFootnote, isStepEndnote)
{
	var nPos = 0;

	if (true === isCurrent)
	{
		if (true === this.Selection.Use)
			nPos = Math.min(this.Selection.StartPos, this.Selection.EndPos);
		else
			nPos = this.CurPos.ContentPos;

	}
	else
	{
		if (true === isNext)
			nPos = 0;
		else
			nPos = this.Content.length - 1;
	}

	// This flag is needed for the case when the cursor is at the end of a run, and at the start of the next one there is a reference to a
	// footnote, and then we need to search for the next footnote
	var isStepOver = !isCurrent;
	if (true === isNext)
	{
		for (var nIndex = nPos, nCount = this.Content.length - 1; nIndex < nCount; ++nIndex)
		{
			var nRes = this.Content[nIndex].GotoFootnoteRef ? this.Content[nIndex].GotoFootnoteRef(true, true === isCurrent && nPos === nIndex, isStepOver, isStepFootnote, isStepEndnote) : 0;

			if (nRes > 0)
				isStepOver = true;
			else  if (-1 === nRes)
				return true;
		}
	}
	else
	{
		for (var nIndex = nPos; nIndex >= 0; --nIndex)
		{
			var nRes = this.Content[nIndex].GotoFootnoteRef ? this.Content[nIndex].GotoFootnoteRef(false, true === isCurrent && nPos === nIndex, isStepOver, isStepFootnote, isStepEndnote) : 0;

			if (nRes > 0)
				isStepOver = true;
			else  if (-1 === nRes)
				return true;
		}
	}

	return false;
};
Paragraph.prototype.GetText = function(oPr)
{
	var oText = new CParagraphGetText();

	oText.SetBreakOnNonText(false);
	
	oText.SetParaSeparator(oPr && undefined !== oPr.ParaSeparator ? oPr.ParaSeparator : "\r\n");
	oText.SetParaNumbering(oPr && undefined !== oPr.Numbering ? oPr.Numbering: true);
	oText.SetParaMath(oPr && undefined !== oPr.Math ? oPr.Math: true);
	oText.SetParaTabSymbol(oPr && undefined !== oPr.TabSymbol ? oPr.TabSymbol: " ");
	oText.SetParaNewLineSeparator(oPr && undefined !== oPr.NewLineSeparator ? oPr.NewLineSeparator: "\r");
	oText.SetTableCellSeparator(oPr && undefined !== oPr.TableCellSeparator ? oPr.TableCellSeparator: "\t");
	oText.SetTableRowSeparator(oPr && undefined !== oPr.TableRowSeparator ? oPr.TableRowSeparator: "\r\n");

	if (true === oText.Numbering)
	{
		var oNumPr = this.GetNumPr();
		if (oNumPr && oNumPr.IsValid())
			oText.Text += this.GetNumberingTextWithSuffix(oPr);
	}

	for (var nIndex = 0, nCount = this.Content.length; nIndex < nCount; ++nIndex)
	{
		if (this.Content[nIndex].Get_Text)
			this.Content[nIndex].Get_Text(oText);
	}

	return oText.Text;
};
Paragraph.prototype.CheckFootnote = function(X, Y, CurPage)
{
	let searchPosXY = this.getSearchPosByXY(X, Y, CurPage, false, false);
	var CurLine = searchPosXY.getLine();

	if (!searchPosXY.isInText())
		return null;

	if (!this.Lines[CurLine])
	{
		return null;
	}
	else if (this.Lines[CurLine].Info & paralineinfo_Notes)
	{
		// TODO Endnotes: add handling of endnotes

		var arrFootnoteRefs = this.private_GetFootnoteRefsInLine(CurLine);
		var nMinDiff = 1000000000;
		var oNote = null;
		for (var nIndex = 0, nCount = arrFootnoteRefs.length; nIndex < nCount; ++nIndex)
		{
			var oFootnoteRef = arrFootnoteRefs[nIndex];
			var oFootnote    = oFootnoteRef.GetFootnote();
			var oPosInfo     = oFootnote.GetPositionInfo();

			if (Math.abs(X - oPosInfo.X) < nMinDiff || Math.abs(X - (oPosInfo.X + oPosInfo.W)) < nMinDiff)
			{
				nMinDiff = Math.min(Math.abs(X - oPosInfo.X), Math.abs(X - (oPosInfo.X + oPosInfo.W)));
				oNote    = oFootnote;
			}
		}

		if (nMinDiff > 10)
			oNote = null;

		return oNote;
	}

	return null;
};
Paragraph.prototype.private_GetFootnoteRefsInLine = function(CurLine)
{
	var arrFootnotes = [];
	var oLine = this.Lines[CurLine];
	for (var CurRange = 0, RangesCount = oLine.Ranges.length; CurRange < RangesCount; ++CurRange)
	{
		var oRange = oLine.Ranges[CurRange];
		for (var CurPos = oRange.StartPos; CurPos <= oRange.EndPos; ++CurPos)
		{
			if (this.Content[CurPos].GetFootnoteRefsInRange)
				this.Content[CurPos].GetFootnoteRefsInRange(arrFootnotes, CurLine, CurRange);
		}
	}
	return arrFootnotes;
};
Paragraph.prototype.CheckParaEnd = function()
{
	// TODO (ParaEnd): Once we get rid of ParaEnd, remove this check
	if (this.Content.length <= 0 || para_Run !== this.Content[this.Content.length - 1].Type || null === this.Content[this.Content.length - 1].GetParaEnd())
	{
		var oEndRun = new ParaRun(this);
		oEndRun.Set_Pr(this.TextPr.Value.Copy());
		oEndRun.Add_ToContent(0, new AscWord.CRunParagraphMark());
		this.Add_ToContent(this.Content.length, oEndRun);
	}
};
Paragraph.prototype.GetLineEndPos = function(CurLine)
{
	if (CurLine < 0 || CurLine >= this.Lines.length)
		return new AscWord.CParagraphContentPos();

	var oLine = this.Lines[CurLine];
	if (!oLine || oLine.Ranges.length <= 0)
		return new AscWord.CParagraphContentPos();

	return this.Get_EndRangePos2(CurLine, oLine.Ranges.length - 1);
};
Paragraph.prototype.CheckCommentStartEnd = function(sCommentId)
{
	var oResult = {Start : false, End : false};
	for (var nIndex = 0, nCount = this.Content.length; nIndex < nCount; ++nIndex)
	{
		var oElement = this.Content[nIndex];
		if (para_Comment === oElement.Type && sCommentId === oElement.GetCommentId())
		{
			if (oElement.IsCommentStart())
				oResult.Start = true;
			else
				oResult.End = true;
		}
	}

	return oResult;
};
Paragraph.prototype.IsColumnBreakOnLeft = function()
{
	var oRunElementsBefore = new CParagraphRunElements(this.Get_ParaContentPos(this.Selection.Use, false, false), 1, null);
	this.GetPrevRunElements(oRunElementsBefore);

	var arrElements = oRunElementsBefore.Elements;
	if (arrElements
		&& 1 === arrElements.length
		&& para_NewLine === arrElements[0].Type
		&& true === arrElements[0].IsColumnBreak())
		return true;

	return false;
};
Paragraph.prototype.Can_CopyCut = function()
{
	return true;
};
Paragraph.prototype.CanUpdateTarget = function(CurPage)
{
	if (this.Pages.length <= 0)
		return false;

	if (this.Pages.length <= CurPage)
		return false;

	if (!this.Pages[CurPage] || !this.Lines[this.Pages[CurPage].EndLine] || !this.Lines[this.Pages[CurPage].EndLine].Ranges || this.Lines[this.Pages[CurPage].EndLine].Ranges.length <= 0)
		return false;

	var nPos = (this.IsSelectionUse() ? this.Selection.EndPos : this.CurPos.ContentPos);

	var oLastLine  = this.Lines[this.Pages[CurPage].EndLine];
	var oLastRange = oLastLine.Ranges[oLastLine.Ranges.length - 1];

	return (oLastRange.EndPos > nPos);
};
Paragraph.prototype.IsInDrawing = function(X, Y, CurPage)
{
	return false;
};
Paragraph.prototype.IsTableBorder = function(X, Y, CurPage)
{
	return null;
};
Paragraph.prototype.GetNumberingInfo = function(oNumberingEngine)
{
	if (!oNumberingEngine || oNumberingEngine.IsStop())
		return;

	oNumberingEngine.CheckParagraph(this);
};
Paragraph.prototype.ClearParagraphFormatting = function(isClearParaPr, isClearTextPr)
{
	if (isClearParaPr
		&& (!this.IsSelectionUse()
		|| this.IsSelectedAll()
		|| !this.Parent.IsSelectedSingleElement()))
	{
		this.Clear_Formatting();
	}

	if (isClearTextPr)
	{
		var oParaTextPr = new ParaTextPr();
		oParaTextPr.Value.Set_FromObject(new CTextPr(), true);

		// Highlight and Lang are not reset when clearing text settings
		oParaTextPr.Value.Lang      = undefined;
		oParaTextPr.Value.HighLight = undefined;

		this.Add(oParaTextPr);
	}
};
Paragraph.prototype.SetParagraphPr = function(oParaPr)
{
	this.SetDirectParaPr(oParaPr);
};
Paragraph.prototype.SetParagraphBidi = function(isRtl)
{
	if (this.Pr.Bidi === isRtl)
		return;

	if (!this.bFromDocument)
	{
		if (this.GetParagraphBidi() !== isRtl)
		{
			let jc = this.GetParagraphAlign();
			if (AscCommon.align_Left === jc)
				this.Set_Align(AscCommon.align_Right);
			else if (AscCommon.align_Right === jc)
				this.Set_Align(AscCommon.align_Left);
		}
	}

	this.private_AddPrChange();
	AscCommon.AddAndExecuteChange(new CChangesParagraphBidi(this, this.Pr.Bidi, isRtl));
};
Paragraph.prototype.GetParagraphBidi = function()
{
	return !!this.Get_CompiledPr2(false).ParaPr.Bidi;
};
Paragraph.prototype.SetParagraphAlign = function(align)
{
	if (this.isRtlDirection() && this.bFromDocument)
	{
		if (AscCommon.align_Left === align)
			align = AscCommon.align_Right;
		else if (AscCommon.align_Right === align)
			align = AscCommon.align_Left;
	}
	
	this.Set_Align(align);
};
Paragraph.prototype.GetParagraphAlign = function()
{
	return this.Get_CompiledPr2(false).ParaPr.Jc;
};
Paragraph.prototype.SetParagraphDefaultTabSize = function(TabSize)
{
	this.Set_DefaultTabSize(TabSize);
};
Paragraph.prototype.SetParagraphSpacing = function(Spacing)
{
	this.Set_Spacing(Spacing, false);
};
Paragraph.prototype.SetParagraphTabs = function(Tabs)
{
	this.Set_Tabs(Tabs);
};
Paragraph.prototype.GetParagraphTabs = function()
{
	return this.Get_CompiledPr2(false).ParaPr.Tabs;
};
Paragraph.prototype.SetParagraphIndent = function(Ind)
{
	var NumPr = this.GetNumPr();
	if (undefined !== Ind.ChangeLevel && 0 !== Ind.ChangeLevel && undefined !== NumPr)
	{
		if (Ind.ChangeLevel > 0)
			this.ApplyNumPr(NumPr.NumId, Math.min(8, NumPr.Lvl + 1));
		else
			this.ApplyNumPr(NumPr.NumId, Math.max(0, NumPr.Lvl - 1));
	}
	else
	{
		this.Set_Ind(Ind, false);
	}
};
Paragraph.prototype.SetParagraphShd = function(Shd)
{
	return this.Set_Shd(Shd, true);
};
Paragraph.prototype.SetParagraphStyle = function(Name)
{
	if (!this.LogicDocument)
		return;

	var StyleId = this.LogicDocument.Get_Styles().GetStyleIdByName(Name, true);
	this.Style_Add(StyleId);
};
Paragraph.prototype.GetParagraphStyle = function()
{
	return this.Style_Get();
};
Paragraph.prototype.SetParagraphStyleById = function(sStyleId)
{
	this.Style_Add(sStyleId);
};
Paragraph.prototype.SetParagraphContextualSpacing = function(Value)
{
	this.Set_ContextualSpacing(Value);
};
Paragraph.prototype.SetParagraphPageBreakBefore = function(Value)
{
	this.Set_PageBreakBefore(Value);
};
Paragraph.prototype.SetParagraphKeepLines = function(Value)
{
	this.Set_KeepLines(Value);
};
Paragraph.prototype.SetParagraphKeepNext = function(Value)
{
	this.Set_KeepNext(Value);
};
Paragraph.prototype.SetParagraphWidowControl = function(Value)
{
	this.Set_WidowControl(Value);
};
Paragraph.prototype.SetParagraphBorders = function(Borders)
{
	this.Set_Borders(Borders);
};
Paragraph.prototype.IncreaseDecreaseFontSize = function(bIncrease)
{
	this.IncDec_FontSize(bIncrease);
};
Paragraph.prototype.GetCurrentParagraph = function(bIgnoreSelection, arrSelectedParagraphs, oPr)
{
	if (arrSelectedParagraphs)
		arrSelectedParagraphs.push(this);

	return this;
};
Paragraph.prototype.Get_FirstParagraph = function()
{
	return this;
};
Paragraph.prototype.GetAllContentControls = function(arrContentControls)
{
	if (!arrContentControls)
		arrContentControls = [];

	for (var nIndex = 0, nCount = this.Content.length; nIndex < nCount; ++nIndex)
	{
		if (this.Content[nIndex].GetAllContentControls)
			this.Content[nIndex].GetAllContentControls(arrContentControls);
	}

	return arrContentControls;
};
Paragraph.prototype.GetTargetPos = function()
{
	return this.Internal_Recalculate_CurPos(false, false, true);
};
Paragraph.prototype.GetSelectedContentControls = function()
{
	var arrContentControls = [];

	if (true === this.Selection.Use)
	{
		var StartPos = this.Selection.StartPos;
		var EndPos   = this.Selection.EndPos;
		if (StartPos > EndPos)
		{
			StartPos = this.Selection.EndPos;
			EndPos   = this.Selection.StartPos;
		}

		for (var Index = StartPos; Index <= EndPos; ++Index)
		{
			if (this.Content[Index].GetSelectedContentControls)
				this.Content[Index].GetSelectedContentControls(arrContentControls);
		}
	}
	else
	{
		if (this.Content[this.CurPos.ContentPos] && this.Content[this.CurPos.ContentPos].GetSelectedContentControls)
			this.Content[this.CurPos.ContentPos].GetSelectedContentControls(arrContentControls);
	}

	return arrContentControls;
};
Paragraph.prototype.AddContentControl = function(nContentControlType)
{
	if (c_oAscSdtLevelType.Inline !== nContentControlType)
		return null;

	if (true === this.IsSelectionUse())
	{
		if (this.Selection.StartPos === this.Selection.EndPos && para_Run !== this.Content[this.Selection.StartPos].Type)
		{
			if (this.Content[this.Selection.StartPos].AddContentControl)
				return this.Content[this.Selection.StartPos].AddContentControl();

			return null;
		}
		else
		{
			var nStartPos = this.Selection.StartPos;
			var nEndPos   = this.Selection.EndPos;
			if (nEndPos < nStartPos)
			{
				nStartPos = this.Selection.EndPos;
				nEndPos   = this.Selection.StartPos;
			}

			for (var nIndex = nStartPos; nIndex <= nEndPos; ++nIndex)
			{
				if (para_Run !== this.Content[nIndex].Type)
				{
					// TODO: Show a message that a Plain text content control cannot be added at this place
					return null;
				}
			}

			// TODO: ParaEnd
			if (nEndPos === this.Content.length - 1)
			{
				nEndPos--;
				this.Content[this.Content.length - 1].RemoveSelection();
			}

			var oContentControl = new CInlineLevelSdt();
			oContentControl.SetPlaceholder(c_oAscDefaultPlaceholderName.Text);
			oContentControl.SetDefaultTextPr(this.GetDirectTextPr());

			if (nEndPos < nStartPos)
			{
				this.Add_ToContent(nStartPos, oContentControl);
				oContentControl.Add_ToContent(0, new ParaRun(this));
				this.Selection.StartPos = nStartPos;
				this.Selection.EndPos   = nStartPos;
			}
			else
			{
				var oNewRun = this.Content[nEndPos].Split_Run(Math.max(this.Content[nEndPos].Selection.StartPos, this.Content[nEndPos].Selection.EndPos));
				this.Add_ToContent(nEndPos + 1, oNewRun);

				oNewRun = this.Content[nStartPos].Split_Run(Math.min(this.Content[nStartPos].Selection.StartPos, this.Content[nStartPos].Selection.EndPos));
				this.Add_ToContent(nStartPos + 1, oNewRun);

				oContentControl.ReplacePlaceHolderWithContent();
				for (var nIndex = nEndPos + 1; nIndex >= nStartPos + 1; --nIndex)
				{
					oContentControl.Add_ToContent(0, this.Content[nIndex]);
					this.Remove_FromContent(nIndex, 1);
				}

				if (oContentControl.IsEmpty())
					oContentControl.ReplaceContentWithPlaceHolder();

				this.Add_ToContent(nStartPos + 1, oContentControl);
				this.Selection.StartPos = nStartPos + 1;
				this.Selection.EndPos   = nStartPos + 1;
			}

			oContentControl.MoveCursorToStartPos();
			oContentControl.SelectAll(1);
			return oContentControl;
		}
	}
	else
	{
		var oContentControl = new CInlineLevelSdt();
		oContentControl.SetDefaultTextPr(this.GetDirectTextPr());
		oContentControl.SetPlaceholder(c_oAscDefaultPlaceholderName.Text);
		oContentControl.ReplaceContentWithPlaceHolder(false);
		this.Add(oContentControl);

		var oContentControlPos = this.Get_PosByElement(oContentControl);
		if (oContentControlPos)
		{
			oContentControl.Get_StartPos(oContentControlPos, oContentControlPos.GetDepth() + 1);
			this.Set_ParaContentPos(oContentControlPos, false, -1, -1);
		}

		oContentControl.SelectContentControl();

		return oContentControl;
	}
};
Paragraph.prototype.GetCurrentPermRanges = function()
{
	let permRanges = [];
	
	let endInfo = this.GetEndInfoByPage(-1);
	if (endInfo)
		permRanges = endInfo.GetPermRanges().slice();
	
	let endPos = Math.min(this.CurPos.ContentPos, this.Content.length - 1);
	for (let pos = 0; pos <= endPos; ++pos)
	{
		this.Content[pos].GetCurrentPermRanges(permRanges, pos === endPos);
	}
	
	return permRanges;
};
Paragraph.prototype.GetPermRangesByPos = function(paraPos)
{
	let state = this.SaveSelectionState();
	this.Set_ParaContentPos(paraPos, false, -1, -1, false);
	let permRanges = this.GetCurrentPermRanges();
	this.LoadSelectionState(state);
	return permRanges;
};
/**
 * Correct the given position so that it falls into some allowed area, but so that the physical
 * position does not change.
 * @param {AscWord.CParagraphContentPos} paraPos
 */
Paragraph.prototype.CorrectPosToPermRanges = function(paraPos)
{
	if (this.GetPermRangesByPos(paraPos).length)
		return paraPos;
	
	let state = new AscWord.ParagraphPosToPermRangeState();
	state.setDirection(true);
	let curPos = paraPos.Get(0);
	for (let pos = curPos; pos < this.Content.length; ++pos)
	{
		state.setPos(pos, 0);
		
		if (this.Content[pos].CorrectPosToPermRanges(state, paraPos, 1, pos === curPos))
			break;
		
		if (state.isStopped())
			break;
	}
	
	if (!state.isFound())
	{
		state.setDirection(false);
		for (let pos = curPos; pos >= 0; --pos)
		{
			state.setPos(pos, 0);
			
			if (this.Content[pos].CorrectPosToPermRanges(state, paraPos, 1, pos === curPos))
				break;
			
			if (state.isStopped())
				break;
		}
	}
	
	return state.isFound() ? state.getCorrectedPos() : paraPos;
};
Paragraph.prototype.IsCurrentPosInComplexFieldCode = function()
{
	let cfStatePos = this.GetCurrentComplexFields(true);
	if (!cfStatePos.length)
		return false;
	
	return cfStatePos[cfStatePos.length - 1].IsFieldCode();
};
Paragraph.prototype.GetCurrentComplexFields = function(bReturnFieldPos)
{
	var arrComplexFields = [];

	var oInfo = this.GetEndInfoByPage(-1);
	if (oInfo)
	{
		for (var nIndex = 0, nCount = oInfo.ComplexFields.length; nIndex < nCount; ++nIndex)
		{
			var oComplexField = oInfo.ComplexFields[nIndex].ComplexField;
			if (oComplexField.IsUse())
			{
				if (bReturnFieldPos)
					arrComplexFields.push(oInfo.ComplexFields[nIndex]);
				else
					arrComplexFields.push(oComplexField);
			}
		}
	}

	var nEndPos = Math.min(this.CurPos.ContentPos, this.Content.length - 1);
	for (var nIndex = 0; nIndex <= nEndPos; ++nIndex)
	{
		if (this.Content[nIndex].GetCurrentComplexFields)
			this.Content[nIndex].GetCurrentComplexFields(arrComplexFields, nIndex === nEndPos, bReturnFieldPos);
	}

	return arrComplexFields;
};
Paragraph.prototype.GetComplexFieldsByPos = function(oParaPos, bReturnFieldPos)
{
	var nLine  = this.CurPos.Line;
	var nRange = this.CurPos.Range;

	var oCurrentPos = this.Get_ParaContentPos(false);
	this.Set_ParaContentPos(oParaPos, false, -1, -1, false);
	var arrComplexFields = this.GetCurrentComplexFields(bReturnFieldPos);
	this.Set_ParaContentPos(oCurrentPos, false, nLine, nRange, false);
	return arrComplexFields;
};
Paragraph.prototype.GetComplexFieldsByXY = function(X, Y, CurPage, bReturnFieldPos)
{
	let searchPosXY = this.getSearchPosByXY(X, Y, CurPage, false, false);
	return this.GetComplexFieldsByPos(searchPosXY.getPos(), bReturnFieldPos);
};
Paragraph.prototype.GetOutlineParagraphs = function(arrOutline, oPr)
{
	if (this.IsEmpty({SkipNewLine : true, SkipComplexFields : true}) && (!oPr || false !== oPr.SkipEmptyParagraphs))
		return;

	var nOutlineLvl = this.GetOutlineLvl();
	if (undefined !== nOutlineLvl
		&& (!oPr
			|| (-1 !== oPr.OutlineStart
				&& -1 !== oPr.OutlineEnd
				&& undefined !== oPr.OutlineStart
				&& undefined !== oPr.OutlineEnd
				&& nOutlineLvl >= oPr.OutlineStart - 1
				&& nOutlineLvl <= oPr.OutlineEnd - 1)))
	{
		arrOutline.push({Paragraph : this, Lvl : nOutlineLvl});
	}
	else if (oPr && oPr.Styles && oPr.Styles.length > 0)
	{
		if (!this.LogicDocument)
			return;

		var oStyles = this.LogicDocument.GetStyles();

		var sStyleId = this.Style_Get();
		if (!sStyleId)
			sStyleId = oStyles.GetDefaultParagraph();

		var oStyle = oStyles.Get(sStyleId);
		if (!oStyle)
			return;

		var sStyleName = oStyle.GetName();
		for (var nIndex = 0, nCount = oPr.Styles.length; nIndex < nCount; ++nIndex)
		{
			if (oPr.Styles[nIndex].Name === sStyleName)
				return arrOutline.push({Paragraph : this, Lvl : !oPr.Styles[nIndex].Lvl ? 0 : oPr.Styles[nIndex].Lvl - 1});
		}
	}

	if (oPr && oPr.SkipDrawings)
		return;

	var arrDrawings = this.GetAllDrawingObjects();
	for (var nDrIndex = 0, nDrCount = arrDrawings.length; nDrIndex < nDrCount; ++nDrIndex)
	{
		var arrContents = arrDrawings[nDrIndex].GetAllDocContents();
		for (var nContentIndex = 0, nContentsCount = arrContents.length; nContentIndex < nContentsCount; ++nContentIndex)
		{
			arrContents[nContentIndex].GetOutlineParagraphs(arrOutline, oPr);
		}
	}
};
Paragraph.prototype.UpdateBookmarks = function(oManager)
{
	for (var nIndex = 0, nCount = this.Content.length; nIndex < nCount; ++nIndex)
	{
		this.Content[nIndex].UpdateBookmarks(oManager);
	}
};
Paragraph.prototype.GetSimilarNumbering = function(oContinueEngine)
{
	if (oContinueEngine.IsFound())
		return;

	oContinueEngine.CheckParagraph(this);
};
Paragraph.prototype.private_CheckUpdateBookmarks = function(Items)
{
	if (!Items)
		return;

	if(!this.LogicDocument)
	{
		return;
	}
	for (var nIndex = 0, nCount = Items.length; nIndex < nCount; ++nIndex)
	{
		var oItem = Items[nIndex];
		if (oItem && para_Bookmark === oItem.Type)
		{
			this.LogicDocument.GetBookmarksManager().SetNeedUpdate(true);
			return;
		}
	}
};
Paragraph.prototype.GetTableOfContents = function(isUnique, isCheckFields)
{
	if (true !== isCheckFields)
		return null;

	for (var nIndex = 0, nCount = this.Content.length; nIndex < nCount; ++nIndex)
	{
		var oResult = this.Content[nIndex].GetComplexField(AscWord.fieldtype_TOC);
		if (oResult)
		{
			var oInstruction = oResult.GetInstruction();
			if(oInstruction && oInstruction.IsTableOfContents())//TOC field can be table of contents or table or figures depending on flags
			{
				return oResult;
			}
		}
	}

	return null;
};
Paragraph.prototype.GetTablesOfFigures = function(arrComplexFields)
{
	for (var nIndex = 0, nCount = this.Content.length; nIndex < nCount; ++nIndex)
	{
		var oResult = this.Content[nIndex].GetComplexField(AscWord.fieldtype_TOC);
		if (oResult)
		{
			var oInstruction = oResult.GetInstruction();
			if(oInstruction && oInstruction.IsTableOfFigures())//TOC field can be table of contents or table or figures depending on flags
			{
				arrComplexFields.push(oResult);
			}
		}
	}
};
Paragraph.prototype.GetComplexFieldsArrayByType = function(nType)
{
	var arrComplexFields = [];
	for (var nIndex = 0, nCount = this.Content.length; nIndex < nCount; ++nIndex)
	{
		this.Content[nIndex].GetComplexFieldsArray(nType, arrComplexFields);
	}

	return arrComplexFields;
};
Paragraph.prototype.AddBookmarkForTOC = function()
{
	let logicDocument = this.GetLogicDocument();
	if (!logicDocument || !logicDocument.IsDocumentEditor())
		return null;

	var oBookmarksManager = logicDocument.GetBookmarksManager();

	var sId   = oBookmarksManager.GetNewBookmarkId();
	var sName = oBookmarksManager.GetNewBookmarkNameTOC();

	this.Add_ToContent(0, new CParagraphBookmark(true, sId, sName));
	this.Add_ToContent(this.Content.length - 1, new CParagraphBookmark(false, sId, sName));

	this.Correct_Content();

	return sName;
};
/**
 * Check whether the paragraph already has a bookmark for a reference to this paragraph
 * @returns {string}
 */
Paragraph.prototype.GetBookmarkRefToParagraph = function()
{
	let startBookmarks = this.private_FindBookmarks(0, this.Content.length - 1);
	if (startBookmarks.length <= 0)
		return "";
	
	let endBookmarks = this.private_FindBookmarks(this.Content.length - 2, 0);
	let pair = this.private_FindPairBookmarks(startBookmarks, endBookmarks, "_Ref");
	if (pair)
		return pair[0].GetBookmarkName();
	
	return "";
};
Paragraph.prototype.AddBookmarkForRef = function()
{
	let logicDocument = this.GetLogicDocument();
	if (!logicDocument || !logicDocument.IsDocumentEditor())
		return null;
	
	let bookmark = this.GetBookmarkRefToParagraph();
	if (bookmark)
		return bookmark;
	
	var oBookmarksManager = logicDocument.GetBookmarksManager();
	var sId   = oBookmarksManager.GetNewBookmarkId();
	var sBookmarkName = oBookmarksManager.GetNewBookmarkNameRef();
	this.Add_ToContent(0, new CParagraphBookmark(true, sId, sBookmarkName));
	this.Add_ToContent(this.Content.length - 1, new CParagraphBookmark(false, sId, sBookmarkName));
	this.Correct_Content();
	return sBookmarkName;
};
Paragraph.prototype.AddBookmarkForNoteRef = function()
{
	if (!this.LogicDocument)
	{
		return null;
	}
	if(!this.Parent)
	{
		return null;
	}
	var oFootnote = this.Parent.IsFootnote(true);
	if(!oFootnote)
	{
		return null;
	}
	var oRef = oFootnote.Ref;
	if(!oRef)
	{
		return null;
	}
	var oRun = oRef.Run;
	if(!oRun)
	{
		return null;
	}
	var oRefParagraph = oRun.Paragraph;
	if(!oRefParagraph)
	{
		return null;
	}
	var nRefPos = -1, nPos;
	for(nPos = 0; nPos < oRun.Content.length; ++nPos)
	{
		if(oRun.Content[nPos] === oRef)
		{
			nRefPos = nPos;
			break;
		}
	}
	if(nRefPos === -1)
	{
		return null;
	}
	var oParaPos = oRun.GetParagraphContentPosFromObject(nRefPos);
	var nRunPos;
	if(oRun.Content.length > 1)
	{
		nRunPos = oParaPos.Get(oParaPos.GetDepth() - 1);
		//split
		if(nRefPos < oRun.Content.length - 1)
		{
			oRun.Split2(nRefPos + 1, oRefParagraph, nRunPos);
		}
		if(nRefPos > 0)
		{
			oRun = oRun.Split2(nRefPos - 1, oRefParagraph, nRunPos);
		}
		oParaPos = oRun.GetParagraphContentPosFromObject(0);
	}
	nRunPos = oParaPos.Get(oParaPos.GetDepth() - 1);
	var aStartBookmarks = oRefParagraph.private_FindBookmarks(nRunPos - 1, 0), aEndBookmarks;
	var sBookmarkName;
	if(aStartBookmarks.length > 0)
	{
		aEndBookmarks = oRefParagraph.private_FindBookmarks(nRunPos + 1, oRefParagraph.Content.length - 1);
		var aPair = oRefParagraph.private_FindPairBookmarks(aStartBookmarks, aEndBookmarks, "_Ref");
		if(aPair)
		{
			return aPair[0].GetBookmarkName();
		}
	}
	var oBookmarksManager = this.LogicDocument.GetBookmarksManager();
	var sId   = oBookmarksManager.GetNewBookmarkId();
	sBookmarkName = oBookmarksManager.GetNewBookmarkNameRef();
	oRefParagraph.Add_ToContent(nRunPos, new CParagraphBookmark(true, sId, sBookmarkName));
	oRefParagraph.Add_ToContent(nRunPos + 2, new CParagraphBookmark(false, sId, sBookmarkName));
	oRefParagraph.Correct_Content();
	return sBookmarkName;
};
Paragraph.prototype.private_FindBookmarks = function(nStart, nEnd)
{
	var nPos;
	var aBookmarks = [], oElement;
	if(nStart < 0 || nEnd < 0)
	{
		return aBookmarks;
	}
	if(nStart >= this.Content.length || nEnd >= this.Content.length)
	{
		return aBookmarks;
	}
	if(nStart < nEnd)
	{
		for(nPos = nStart; nPos <= nEnd; ++nPos)
		{
			oElement = this.Content[nPos];
			if(oElement.GetType() === para_Bookmark)
			{
				aBookmarks.push(oElement);
			}
			if(oElement.IsEmpty())
			{
				continue;
			}
			else
			{
				break;
			}
		}
	}
	else
	{
		for(nPos = nStart; nPos >= nEnd; --nPos)
		{
			oElement = this.Content[nPos];
			if(oElement.GetType() === para_Bookmark)
			{
				aBookmarks.push(oElement);
			}
			if(oElement.IsEmpty())
			{
				continue;
			}
			else
			{
				break;
			}
		}
	}
	return aBookmarks;
};
Paragraph.prototype.private_FindPairBookmarks = function(aStartBookmarks, aEndBookmarks, sPrefix)
{
	if(aStartBookmarks.length > 0 && aEndBookmarks.length > 0)
	{
		for(var nStart = 0; nStart < aStartBookmarks.length; ++nStart)
		{
			var oStart = aStartBookmarks[nStart], oEnd;
			var sName = oStart.GetBookmarkName();
			for(var nEnd = 0; nEnd < aEndBookmarks.length; ++nEnd)
			{
				oEnd = aEndBookmarks[nEnd];
				if(sName && sName.indexOf(sPrefix) === 0 &&
				 oStart.GetBookmarkId() === oEnd.GetBookmarkId() && 
				 oStart.IsStart() && !oEnd.IsStart())
				{
					break;
				}
			}
			if(nEnd < aEndBookmarks.length)
			{
				return [oStart, oEnd];
			}
		}
	}
	return null;
};
Paragraph.prototype.private_GetLastSEQPos = function(sCaption)
{
	var nPos, oElement, oFieldPos = -1;
	for(nPos = this.Content.length - 1; nPos > -1; --nPos)
	{
		oElement = this.Content[nPos];
		if(oElement.Type === para_Run)
		{
			oFieldPos = oElement.GetLastSEQPos(sCaption);
			if(oFieldPos)
			{
				return oFieldPos;
			}
		}
		else if(oElement.Type === para_Field)
		{
			var oContentPos = this.GetPosByElement(oElement);
			if (oContentPos)
			{
				oContentPos.Add(oElement.Content.length);
				return oContentPos;
			}
		}
	}
	return null;
};
Paragraph.prototype.CanAddRefAfterSEQ = function(sCaption)
{
	
	if (!this.LogicDocument)
		return false;
	var oSEQPos = this.private_GetLastSEQPos(sCaption);
	if(!oSEQPos)
	{
		return false;
	}
	var nRunPos = oSEQPos.Get(oSEQPos.GetDepth() - 1);
	var arrClasses = this.Get_ClassesByPos(oSEQPos);
	var oParaElement, oParent;
	if (1 === arrClasses.length && (arrClasses[arrClasses.length - 1].Type === para_Run || arrClasses[arrClasses.length - 1].Type === para_Field))
	{
		oParaElement    = arrClasses[arrClasses.length - 1];
		oParent = this;
	}
	else if (arrClasses.length >= 2 && (arrClasses[arrClasses.length - 1].Type === para_Run || arrClasses[arrClasses.length - 1].Type === para_Field))
	{
		oParaElement    = arrClasses[arrClasses.length - 1];
		oParent = arrClasses[arrClasses.length - 2];
	}
	else
	{
		return false;
	}
	var nPos, oElement;
	for(nPos = oParent.Content.length - 2; nPos > nRunPos; nPos--)
	{
		oElement = oParent.Content[nPos];
		if(oElement.GetType() === para_Run)
		{
			var oPr =
			{
				SkipNewLine : true,
				SkipSpace   : true,
				SkipTab     : true
			};
			if(!oElement.Is_Empty(oPr))
			{
				return true;
			}
		}
		else if((oElement.GetType() === para_Math_Run
		|| oElement.GetType() === para_InlineLevelSdt
		|| oElement.GetType() === para_Math) && !oElement.IsEmpty())
		{
			return true;
		}
	}
	if(oParaElement.Type === para_Run)
	{
		var nPosInRun = oSEQPos.Get(oSEQPos.GetDepth());
		if(nPosInRun < oParaElement.Content.length - 1)
		{
			nPos = oParaElement.FindNoSpaceElement(nPosInRun);
			if(nPos > -1)
			{
				return true;
			}
		}
	}
	return false;
};
Paragraph.prototype.AddBookmarkForCaption = function(sCaption, isOnlyText, isTOC)
{
	if (!this.LogicDocument)
		return null;
	
	if(isOnlyText && !this.CanAddRefAfterSEQ(sCaption))
	{
		return null;
	}
	var oParaPos = this.private_GetLastSEQPos(sCaption);
	if(!oParaPos)
	{
		return null;
	}
	var arrClasses = this.Get_ClassesByPos(oParaPos);
	var oParent, nRunPos, nPosInRun, oElement;
	var sBookmarkName = null, sId;
	if (1 === arrClasses.length &&
		(arrClasses[arrClasses.length - 1].Type === para_Run || arrClasses[arrClasses.length - 1].Type === para_Field))
	{
		oElement    = arrClasses[arrClasses.length - 1];
		oParent = this;
	}
	else if (arrClasses.length >= 2 &&
		(arrClasses[arrClasses.length - 1].Type === para_Run || arrClasses[arrClasses.length - 1].Type === para_Field))
	{
		oElement    = arrClasses[arrClasses.length - 1];
		oParent = arrClasses[arrClasses.length - 2];
	}
	else
	{
		return null;
	}
	var oBookmarksManager = this.LogicDocument.GetBookmarksManager();
	
	nRunPos = oParaPos.Get(oParaPos.GetDepth() - 1);
	nPosInRun = oParaPos.Get(oParaPos.GetDepth());
	
	var aStartBookmarks = [], aEndBookmarks = [];
	var nPos, aPair, nFindPos;
	if(isOnlyText)
	{
		var bCurrentRun = false;
		var nBookmarkPos = nRunPos + 1;
		if(oElement.Type === para_Run)
		{
			nFindPos = oElement.FindNoSpaceElement(nPosInRun);
			if(nFindPos > -1)
			{
				nPosInRun = nFindPos;
				oElement.Split2(nPosInRun, oParent, nRunPos);
				bCurrentRun = true;
			}
		}
		if(!bCurrentRun)
		{
			for(nPos = nRunPos + 1; nPos < oParent.Content.length; ++nPos)
			{
				oElement = oParent.Content[nPos];
				nBookmarkPos = nPos;
				if(oElement.GetType() === para_Run)
				{
					nFindPos = oElement.FindNoSpaceElement(0);
					if(nFindPos > -1)
					{
						if(nFindPos > 0)
						{
							oElement.Split2(nFindPos, oParent, nPos);
							nBookmarkPos = nPos + 1;
						}
						break;
					}
				}
				else if(!oElement.IsEmpty())
				{
					break;
				}
			}
		}
		aStartBookmarks = oParent.private_FindBookmarks(nBookmarkPos - 1, 0);
		if(aStartBookmarks.length > 0)
		{
			aEndBookmarks = oParent.private_FindBookmarks(oParent.Content.length - 2, nBookmarkPos + 1);
			aPair = oParent.private_FindPairBookmarks(aStartBookmarks, aEndBookmarks, isTOC ? "_Toc" : "_Ref");
			if(aPair)
			{
				return aPair[0].GetBookmarkName();
			}
		}
		sId = oBookmarksManager.GetNewBookmarkId();
		if(isTOC)
		{
			sBookmarkName = oBookmarksManager.GetNewBookmarkNameTOC();
		}
		else
		{
			sBookmarkName = oBookmarksManager.GetNewBookmarkNameRef();
		}
		oParent.Add_ToContent(oParent.Content.length - 1, new CParagraphBookmark(false, sId, sBookmarkName));
		oParent.Add_ToContent(nBookmarkPos, new CParagraphBookmark(true, sId, sBookmarkName));
		oParent.Correct_Content();
	}
	else
	{
		if(oElement.Type === para_Run)
		{
			if(nPosInRun < oElement.Content.length)
			{
				oElement.Split2(nPosInRun, oParent, nRunPos);
			}
		}
		aStartBookmarks = oParent.private_FindBookmarks(0, nRunPos - 1);
		if(aStartBookmarks.length > 0)
		{
			aEndBookmarks = oParent.private_FindBookmarks(nRunPos + 1, oParent.Content.length - 1);
			aPair = oParent.private_FindPairBookmarks(aStartBookmarks, aEndBookmarks, "_Ref");
			if(aPair)
			{
				return aPair[0].GetBookmarkName();
			}
		}
		sId = oBookmarksManager.GetNewBookmarkId();
		sBookmarkName = oBookmarksManager.GetNewBookmarkNameRef();
		nRunPos = oParaPos.Get(oParaPos.GetDepth() - 1);
		oParent.Add_ToContent(nRunPos + 1, new CParagraphBookmark(false, sId, sBookmarkName));
		oParent.Add_ToContent(0, new CParagraphBookmark(true, sId, sBookmarkName));
		oParent.Correct_Content();
	}
	return sBookmarkName;
};
Paragraph.prototype.AddBookmarkChar = function(oBookmarkChar, isUseSelection, isStartSelection)
{
	var oParaPos   = this.Get_ParaContentPos(isUseSelection, isStartSelection, false);
	var arrClasses = this.Get_ClassesByPos(oParaPos);

	var oRun, oParent;
	if (1 === arrClasses.length && arrClasses[arrClasses.length - 1].Type === para_Run)
	{
		oRun    = arrClasses[arrClasses.length - 1];
		oParent = this;
	}
	else if (arrClasses.length >= 2 && arrClasses[arrClasses.length - 1].Type === para_Run)
	{
		oRun    = arrClasses[arrClasses.length - 1];
		oParent = arrClasses[arrClasses.length - 2];
	}
	else
	{
		return false;
	}

	var oRunPos = oParaPos.Get(oParaPos.GetDepth() - 1);
	oRun.Split2(oParaPos.Get(oParaPos.GetDepth()), oParent, oRunPos);
	oParent.Add_ToContent(oRunPos + 1, oBookmarkChar);

	return true;
};
/**
 * Add a bookmark attached to the start of this paragraph
 * @param {string} sBookmarkName
 */
Paragraph.prototype.AddBookmarkAtBegin = function(sBookmarkName)
{
	if (!this.LogicDocument)
		return;

	var oBookmarksManager = this.LogicDocument.GetBookmarksManager();

	var sId = oBookmarksManager.GetNewBookmarkId();

	this.Add_ToContent(0, new CParagraphBookmark(true, sId, sBookmarkName));
	this.Add_ToContent(1, new CParagraphBookmark(false, sId, sBookmarkName));

	this.Correct_Content();
};
/**
 * Check whether at the given point we have a complex field of type PAGEREF with the hyperlink = true flag
 * @param X
 * @param Y
 * @param CurPage
 * @returns {?CComplexField}
 */
Paragraph.prototype.CheckPageRefLink = function(X, Y, CurPage)
{
	var arrComplexFields = this.GetComplexFieldsByXY(X, Y, CurPage);
	for (var nIndex = 0, nCount = arrComplexFields.length; nIndex < nCount; ++nIndex)
	{
		var oComplexField = arrComplexFields[nIndex];
		var oInstruction  = oComplexField.GetInstruction();
		if (oInstruction && AscWord.fieldtype_PAGEREF === oInstruction.GetType() && oInstruction.IsHyperlink())
			return oComplexField;
	}

	return null;
};
/**
 * Get the absolute value of the first non-empty page
 * @returns {number}
 */
Paragraph.prototype.GetFirstNonEmptyPageAbsolute = function()
{
	var nPagesCount = this.Pages.length;
	var nCurPage    = 0;

	while (this.IsEmptyPage(nCurPage, true))
	{
		if (nCurPage >= nPagesCount - 1)
			break;

		nCurPage++;
	}

	return this.GetAbsolutePage(nCurPage);
};
/**
 * Remove all tabs in the paragraph except the first one.
 * @returns {boolean} Whether there was at least one tab
 */
Paragraph.prototype.RemoveTabsForTOC = function()
{
	var isTab = false;
	for (var nIndex = 0, nCount = this.Content.length; nIndex < nCount; ++nIndex)
	{
		if (this.Content[nIndex].RemoveTabsForTOC(isTab))
			isTab = true;
	}

	return isTab;
};
/**
 * Check whether this paragraph lies in a table
 * @returns {boolean}
 */
Paragraph.prototype.IsTableCellContent = function(bReturnCell)
{
	if (bReturnCell)
		return (this.Parent ? this.Parent.IsTableCellContent(true) : null);
	
	return !!(this.Parent && this.Parent.IsTableCellContent());
};
/**
 * Check whether this paragraph is the last one in a cell (return false if the paragraph does not lie in a table at all)
 * @returns {boolean}
 */
Paragraph.prototype.IsLastParagraphInCell = function()
{
	let oDocContent = this.GetParent();
	if (!oDocContent)
		return false;

	let oCell = oDocContent.IsTableCellContent(true);
	if (!oCell)
		return false;

	let oCellContent = oCell.GetContent();
	return (this === oCellContent.GetLastParagraph());
};
/**
 * Get an element of the paragraph content
 * @param nIndex
 * @returns {?CParagraphContentBase}
 */
Paragraph.prototype.GetElement = function(nIndex)
{
	if (nIndex < 0 || nIndex >= this.Content.length)
		return null;

	return this.Content[nIndex];
};
/**
 * Get the number of elements of the paragraph content
 * @returns {Number}
 */
Paragraph.prototype.GetElementsCount = function()
{
	// TODO: (ParaEnd) We return -1, since the last ParaRun is used only for the paragraph end mark
	return this.Content.length - 1;
};
/**
 * Check whether a simple change of the paragraph occurred, currently this is only adding/removing comments.
 * (can be not in an array).
 * @param {[CChangesBase] | CChangesBase} arrChanges
 * @returns {boolean}
 */
Paragraph.prototype.IsParagraphSimpleChanges = function(arrChanges)
{
	var _arrChanges = arrChanges;
	if (!arrChanges.length)
		_arrChanges = [arrChanges];

	for (var nChangesIndex = 0, nChangesCount = _arrChanges.length; nChangesIndex < nChangesCount; ++nChangesIndex)
	{
		if (!_arrChanges[nChangesIndex].IsParagraphSimpleChanges())
			return false;
	}

	return true;
};
/**
 * Get the compiled settings of the paragraph end character
 * @returns {CTextPr}
 */
Paragraph.prototype.GetParaEndCompiledPr = function()
{
	var oLogicDocument = this.bFromDocument ? this.LogicDocument : null;

	var oTextPr = this.Get_CompiledPr2(false).TextPr.Copy();
	if (oLogicDocument && undefined !== this.TextPr.Value.RStyle)
	{
		var oStyles = oLogicDocument.GetStyles();
		if (this.TextPr.Value.RStyle !== oStyles.GetDefaultHyperlink())
		{
			var oStyleTextPr = oStyles.Get_Pr(this.TextPr.Value.RStyle, styletype_Character).TextPr;
			oTextPr.Merge(oStyleTextPr);
		}
	}

	oTextPr.Merge(this.TextPr.Value);
	oTextPr.CheckFontScale();
	
	let layoutCoeff = this.getLayoutFontSizeCoefficient();
	oTextPr.FontSize   *= layoutCoeff;
	oTextPr.FontSizeCS *= layoutCoeff;
	
	return oTextPr;
};
Paragraph.prototype.GetLastParagraph = function()
{
	return this;
};
Paragraph.prototype.GetFirstParagraph = function()
{
	return this;
};
Paragraph.prototype.GetParagraph = function()
{
	return this;
};
/**
 * Get the number of the page on which the numbering is located
 * @param {boolean} isAbsolute return the absolute page number or not
 * @returns {number}
 */
Paragraph.prototype.GetNumberingPage = function(isAbsolute)
{
	if (!this.HaveNumbering())
		return 0;

	return isAbsolute ? this.GetAbsolutePage(this.Numbering.Page) : this.Numbering.Page;
};
/**
 * Get the calculated value for the numbered list
 * @returns {number} -1 - either this paragraph has no list, or this paragraph has not been calculated
 */
Paragraph.prototype.GetNumberingCalculatedValue = function()
{
	return this.Numbering.GetCalculatedValue();
};
/**
 * Check whether any placeholder is currently selected, if so, return the controlling object
 * @param {AscWord.CParagraphContentPos} [oContentPos=undefined] - If not set, then check by the current selection and cursor
 * @returns {null | CInlineLevelSdt}
 */
Paragraph.prototype.GetPlaceHolderObject = function(oContentPos)
{
	var oInfo = new CSelectedElementsInfo();
	this.GetSelectedElementsInfo(oInfo, oContentPos, 0);

	let oSdt  = oInfo.GetInlineLevelSdt();
	let oMath = oInfo.GetMath();
	
	if (oSdt && (oSdt.IsPlaceHolder() || !oSdt.CanPlaceCursorInside()))
		return oSdt;
	else if (oMath && oMath.IsMathContentPlaceholder())
		return oMath;

	return null;
};
/**
 * Check whether any presentation field is currently selected, if so, return the controlling object
 * @param {AscWord.CParagraphContentPos} [oContentPos=undefined] - If not set, then check by the current selection and cursor
 * @returns {null | AscCommonWord.CPresentationField}
 */
Paragraph.prototype.GetPresentationField = function(oContentPos)
{
	var oInfo = new CSelectedElementsInfo();
	this.GetSelectedElementsInfo(oInfo, oContentPos, 0);

	var oPresentationField = oInfo.GetPresentationField();
	if (oPresentationField)
		return oPresentationField;

	return null;
};
Paragraph.prototype.GetAllFields = function(isUseSelection, arrFields)
{
	if (!arrFields)
		arrFields = [];

	if (isUseSelection && true !== this.Selection.Use)
	{
		var arrParaFields = this.GetCurrentComplexFields();
		for (let nIndex = 0, nCount = arrParaFields.length; nIndex < nCount; ++nIndex)
		{
			arrFields.push(arrParaFields[nIndex]);
		}

		let tempFields = [];
		this.Content[this.CurPos.ContentPos].GetAllFields(false, tempFields);
		for (let nIndex = 0, nCount = tempFields.length; nIndex < nCount; ++nIndex)
		{
			if (tempFields[nIndex] instanceof AscWord.CSimpleField)
				arrFields.push(tempFields[nIndex]);
		}

		return arrFields;
	}

	var nStartPos = isUseSelection ?
		(this.Selection.StartPos < this.Selection.EndPos ? this.Selection.StartPos : this.Selection.EndPos)
		: 0;

	var nEndPos = isUseSelection ?
		(this.Selection.StartPos < this.Selection.EndPos ? this.Selection.EndPos : this.Selection.StartPos)
		: this.Content.length - 1;

	for (var nIndex = nStartPos; nIndex <= nEndPos; ++nIndex)
	{
		this.Content[nIndex].GetAllFields(isUseSelection, arrFields);
	}

	return arrFields;
};
Paragraph.prototype.GetAllComplexFields = function(fields)
{
	let allFields = this.GetAllFields();
	fields = fields ? fields : [];
	for (let i = 0; i < allFields.length; ++i)
	{
		let f = allFields[i];
		if ((f instanceof AscWord.ComplexField) && -1 === fields.indexOf(f))
			fields.push(f);
	}
	return fields;
};
/**
 * Are narrowed-width spaces between words used?
 * @returns {boolean}
 */
Paragraph.prototype.IsCondensedSpaces = function()
{
	if (this.bFromDocument && this.LogicDocument && this.LogicDocument.GetCompatibilityMode() >= AscCommon.document_compatibility_mode_Word15 && this.Get_CompiledPr2(false).ParaPr.Jc === align_Justify)
		return true;

	return false;
};
Paragraph.prototype.IsBalanceSingleByteDoubleByteWidth = function()
{
	let oLogicDocument = this.GetLogicDocument();
	return (oLogicDocument && oLogicDocument.IsDocumentEditor() ? oLogicDocument.IsBalanceSingleByteDoubleByteWidth() : false);
};
Paragraph.prototype.isAutoHyphenation = function()
{
	let logicDocument = this.GetLogicDocument();
	if (logicDocument && logicDocument.IsDocumentEditor())
		return logicDocument.GetDocumentSettings().isAutoHyphenation();
	
	return false;
};
/**
 * Get one next text character, if the next element exists and is a text one
 * @param {AscWord.CParagraphContentPos} [paraPos=undefined] If not set, then from the current position
 * @returns {string}
 */
Paragraph.prototype.getNextCharacter = function(paraPos)
{
	let state = this.SaveSelectionState();
	
	this.RemoveSelection();
	
	if (paraPos)
		this.Set_ParaContentPos(paraPos, false, -1, -1);
	
	let startPos = this.GetParaContentPos(false, false, false);
	
	this.MoveCursorRight(false);
	let endPos = this.GetParaContentPos(false, false, false);
	
	this.StartSelectionFromCurPos();
	this.SetSelectionContentPos(startPos, endPos, false);
	
	let result = this.GetSelectedText(false);
	
	this.LoadSelectionState(state);
	
	return result;
};
/**
 * Select the word near which the cursor is
 * @returns {boolean}
 */
Paragraph.prototype.SelectCurrentWord = function()
{
	if (this.Selection.Use)
		return false;

	var oInfo = this.private_GetCurrentWordParaPos();
	if (!oInfo)
		return false;

	// Temporarily set the selection from the start to the end of the word
	this.Selection.Use = true;
	this.Set_SelectionContentPos(oInfo.Start, oInfo.End);
	this.Document_SetThisElementCurrent();

	return true;
};
/**
 * Get the current word (or part of the current word)
 * @param direction {number} -1 - the part before the cursor, 1 - the part after the cursor, 0 (or not set) the whole word
 * @returns {string}
 */
Paragraph.prototype.getCurrentWord = function(direction)
{
	return this.GetCurrentWord(direction);
};
Paragraph.prototype.GetCurrentWord = function(nDirection)
{
	if (this.IsSelectionUse())
		return "";

	var oInfo = this.private_GetCurrentWordParaPos();
	if (!oInfo)
		return "";

	var oState = this.SaveSelectionState();

	var oStartPos, oEndPos;
	if (!nDirection)
	{
		oStartPos = oInfo.Start;
		oEndPos   = oInfo.End;
	}
	else if (nDirection < 0)
	{
		oStartPos = oInfo.Start;
		oEndPos   = this.Get_ParaContentPos(false, false);
	}
	else
	{
		oStartPos = this.Get_ParaContentPos(false, false);
		oEndPos   = oInfo.End;
	}

	this.Selection.Use = true;
	this.Set_SelectionContentPos(oStartPos, oEndPos);

	var sText = this.GetSelectedText(true, {Numbering : false});

	this.LoadSelectionState(oState);

	return sText;
};
/**
 * Replace the current word (or part of the current word) with the given string
 * @param nDirection {number} -1 - the part before the cursor, 1 - the part after the cursor, 0 (or not set) the whole word
 * @param sReplace {string}
 * @returns {boolean}
 */
Paragraph.prototype.ReplaceCurrentWord = function(nDirection, sReplace)
{
	if (this.IsSelectionUse())
		return false;

	var oInfo = this.private_GetCurrentWordParaPos();
	if (!oInfo)
		return false;

	var oStartPos, oEndPos;
	if (!nDirection)
	{
		oStartPos = oInfo.Start;
		oEndPos   = oInfo.End;
	}
	else if (nDirection < 0)
	{
		oStartPos = oInfo.Start;
		oEndPos   = this.Get_ParaContentPos(false, false);
	}
	else
	{
		oStartPos = this.Get_ParaContentPos(false, false);
		oEndPos   = oInfo.End;
	}

	return this.private_ReplaceSubstring(sReplace, oStartPos, oEndPos);
};
Paragraph.prototype.private_ReplaceSubstring = function(replaceString, startPos, endPos)
{
	var _startPos = startPos.Copy();
	var inRunPos = startPos.Get(_startPos.GetDepth());
	_startPos.DecreaseDepth(1);
	
	let run = this.GetClassByPos(_startPos);
	if (!run || !(run instanceof AscWord.CRun))
		return false;
	
	this.TurnOffCorrectContent();
	this.Selection.Use = true;
	this.Set_SelectionContentPos(startPos, endPos);
	this.Remove(1, false, false, true, false);
	this.RemoveSelection();
	this.TurnOnCorrectContent();
	
	if (this.GetClassByPos(_startPos) !== run
		|| run.GetElementsCount() < inRunPos)
		return false;
	
	run.AddText(replaceString, inRunPos);
	run.SetThisElementCurrentInParagraph();
	
	return true;
};
Paragraph.prototype.private_GetCurrentWordParaPos = function()
{
	var oLItem = this.GetPrevRunElement();
	var oRItem = this.GetNextRunElement();

	if (!oLItem && !oRItem)
		return null;

	var oStartPos = null;
	var oEndPos   = null;

	var oCurPos = this.Get_ParaContentPos(false, false);

	var oSearchSPos = new CParagraphSearchPos();
	var oSearchEPos = new CParagraphSearchPos();

	if (oRItem && oLItem && para_Text === oRItem.Type && para_Text === oLItem.Type)
	{
		if (oRItem.IsPunctuation() && !oLItem.IsPunctuation())
			oRItem = null;
		else if (!oRItem.IsPunctuation() && oLItem.IsPunctuation())
			oLItem = null;
	}

	if (!oRItem || para_Text !== oRItem.Type)
	{
		oEndPos = oCurPos;
	}
	else
	{
		oSearchEPos.SetTrimSpaces(true);
		this.Get_WordEndPos(oSearchEPos, oCurPos);

		if (true !== oSearchEPos.Found)
			return null;

		oEndPos = oSearchEPos.Pos;
	}

	if (!oLItem || para_Text !== oLItem.Type)
	{
		oStartPos = oCurPos;
	}
	else
	{
		this.Get_WordStartPos(oSearchSPos, oCurPos);

		if (true !== oSearchSPos.Found)
			return null;

		oStartPos = oSearchSPos.Pos;
	}

	if (!oStartPos || !oEndPos || 0 === oStartPos.Compare(oEndPos))
		return null;

	return {
		Start : oStartPos,
		End   : oEndPos
	};
};
/**
 * Get the current word (or part of the current word)
 * @param nDirection {number} -1 - the part before the cursor, 1 - the part after the cursor, 0 (or not set) the whole word
 * @returns {string}
 */
Paragraph.prototype.GetCurrentSentence = function(nDirection)
{
	if (this.IsSelectionUse())
		return "";
	
	var oInfo = this.private_GetCurrentSentenceParaPos();
	if (!oInfo)
		return "";
	
	let state = this.SaveSelectionState();
	
	let startPos, endPos;
	if (!nDirection)
	{
		startPos = oInfo.Start;
		endPos   = oInfo.End;
	}
	else if (nDirection < 0)
	{
		startPos = oInfo.Start;
		endPos   = this.Get_ParaContentPos(false, false);
		if (endPos.Compare(startPos) < 0)
			endPos = startPos.Copy();
	}
	else
	{
		startPos = this.Get_ParaContentPos(false, false);
		endPos   = oInfo.End;
		if (startPos.Compare(oInfo.Start) < 0)
			startPos = oInfo.Start;
	}
	
	this.Selection.Use = true;
	this.Set_SelectionContentPos(startPos, endPos);
	
	let text = this.GetSelectedText(true, {Numbering : false});
	
	this.LoadSelectionState(state);
	
	return text;
};
Paragraph.prototype.private_GetCurrentSentenceParaPos = function()
{
	// TODO: Sort out the reviewed text, how to take it into account correctly
	let startPos = null;
	let endPos   = null;
	
	let contentPos = this.Get_ParaContentPos(false, false);
	
	let searchPos = new CParagraphSearchPos();
	searchPos.InitComplexFields(this.GetComplexFieldsByPos(contentPos, true));
	this.CheckRunContent(function(run, startPosInRun, endPosInRun, paraPos)
	{
		for (let pos = endPosInRun - 1; pos >= startPosInRun; --pos)
		{
			if (run.Content[pos].IsSentenceEndMark())
			{
				paraPos.Update(pos + 1, paraPos.GetDepth() + 1);
				startPos = paraPos.Copy();
				return true;
			}
		}
	}, null, contentPos, true, false);
	
	if (!startPos)
		startPos = this.GetStartPos();
	
	this.CheckRunContent(function(run, startPosInRun, endPosInRun, paraPos)
	{
		for (let pos = startPosInRun; pos < endPosInRun; ++pos)
		{
			if (run.Content[pos].IsSentenceEndMark())
			{
				paraPos.Update(pos + 1, paraPos.GetDepth() + 1);
				endPos = paraPos.Copy();
				return true;
			}
		}
	}, contentPos, null, true, true);
	
	if (!endPos)
		endPos = this.GetEndPos();
	
	// Skip all non-text elements at the start
	this.CheckRunContent(function(run, startPosInRun, endPosInRun, paraPos)
	{
		for (let pos = startPosInRun; pos < endPosInRun; ++pos)
		{
			if (run.Content[pos].IsText())
			{
				paraPos.Update(pos, paraPos.GetDepth() + 1);
				startPos = paraPos.Copy();
				return true;
			}
		}
	}, startPos, endPos, true, true);
	
	if (!startPos || !endPos || startPos.IsEqual(endPos))
		return null;
	
	return {
		Start : startPos,
		End   : endPos
	};
};
/**
 * Replace the current sentence (or part of the current sentence) with the given string
 * @param direction {number} -1 - the part before the cursor, 1 - the part after the cursor, 0 (or not set) the whole word
 * @param replaceString {string}
 * @returns {boolean}
 */
Paragraph.prototype.ReplaceCurrentSentence = function(direction, replaceString)
{
	if (this.IsSelectionUse())
		return false;
	
	let posInfo = this.private_GetCurrentSentenceParaPos();
	if (!posInfo)
		return false;
	
	let startPos, endPos;
	if (!direction)
	{
		startPos = posInfo.Start;
		endPos   = posInfo.End;
	}
	else if (direction < 0)
	{
		startPos = posInfo.Start;
		endPos   = this.Get_ParaContentPos(false, false);
		if (endPos.Compare(startPos) < 0)
			endPos = startPos.Copy();
	}
	else
	{
		startPos = this.Get_ParaContentPos(false, false);
		endPos   = posInfo.End;
		if (startPos.Compare(posInfo.Start) < 0)
			startPos = posInfo.Start;
	}
	
	return this.private_ReplaceSubstring(replaceString, startPos, endPos);
};
/**
 * Add text move marks during review
 * @param {boolean} isFrom
 * @param {boolean} isStart
 * @param {string} sMarkId
 */
Paragraph.prototype.AddTrackMoveMark = function(isFrom, isStart, sMarkId)
{
	if (!this.Selection.Use)
		return;

	var oStartContentPos = this.Get_ParaContentPos(true, true);
	var oEndContentPos   = this.Get_ParaContentPos(true, false);

	if (oStartContentPos.Compare(oEndContentPos) > 0)
	{
		var oTemp        = oStartContentPos;
		oStartContentPos = oEndContentPos;
		oEndContentPos   = oTemp;
	}

	var nStartPos = oStartContentPos.Get(0);
	var nEndPos   = oEndContentPos.Get(0);

	// TODO: Once we get rid of ParaEnd, this will need to be reworked here.
	if (this.Content.length - 1 === nEndPos && !isStart)
	{
		if (true === this.Selection_CheckParaEnd())
		{
			var oEndRun = this.GetParaEndRun();
			oEndRun.AddAfterParaEnd(new AscWord.CRunRevisionMove(false, isFrom, sMarkId));
			return;
		}
		else
		{
			oEndContentPos = this.Get_EndPos(false);
			nEndPos        = oEndContentPos.Get(0);
		}
	}

	if (!isStart)
	{
		var oNewElementE = this.Content[nEndPos].Split(oEndContentPos, 1);
		if (oNewElementE)
		{
			this.AddToContent(nEndPos + 1, oNewElementE);
			oNewElementE.RemoveSelection();
		}

		this.AddToContent(nEndPos + 1, new CParaRevisionMove(false, isFrom, sMarkId));
	}

	if (isStart)
	{
		var nSelectionStartPos = this.Selection.StartPos;
		var nSelectionEndPos   = this.Selection.EndPos;

		var oNewElementS = this.Content[nStartPos].Split(oStartContentPos, 1);
		if (oNewElementS)
		{
			this.AddToContent(nStartPos + 1, oNewElementS);
			oNewElementS.SelectAll();
			this.Content[nStartPos].RemoveSelection();

			nSelectionStartPos++;
			nSelectionEndPos++;
			nStartPos++;
		}

		this.AddToContent(nStartPos, new CParaRevisionMove(true, isFrom, sMarkId));

		this.Selection.StartPos = nSelectionStartPos + 1;
		this.Selection.EndPos   = nSelectionEndPos + 1;
	}
};
/**
 * Remove the given element from the paragraph, if it is here
 * @param element
 */
Paragraph.prototype.RemoveElement = function(element)
{
	for (let i = 0, count = this.Content.length; i < count; ++i)
	{
		let item = this.Content[i];
		if (item === element)
		{
			this.RemoveFromContent(i, 1);
			return true;
		}
		else if (item.RemoveElement(element))
		{
			return true;
		}
	}
	return false;
};
/**
 * Go through all runs with the given function
 * @param fCheck - function for checking the run content
 * @param {AscWord.CParagraphContentPos} oStartPos
 * @param {AscWord.CParagraphContentPos} oEndPos
 * @param {boolean} [isCurrentPos=false]
 * @param {boolean} [isForward=true]
 * @returns {boolean}
 */
Paragraph.prototype.CheckRunContent = function(fCheck, oStartPos, oEndPos, isCurrentPos, isForward)
{
	if (undefined === isForward || null === isForward)
		isForward = true;
	
	let nStartPos = oStartPos ? oStartPos.Get(0) : 0;
	let nEndPos   = oEndPos ? oEndPos.Get(0) : this.Content.length - 1;

	let oCurrentPos = isCurrentPos ? new AscWord.CParagraphContentPos() : null;
	
	let self = this;
	function RunContent(pos)
	{
		let _s = oStartPos && pos === nStartPos ? oStartPos : null;
		let _e = oEndPos && pos === nEndPos ? oEndPos : null;
		
		if (oCurrentPos)
			oCurrentPos.Update(pos, 0);
		
		return !!(self.Content[pos].CheckRunContent(fCheck, _s, _e, 1, oCurrentPos, isForward));
	}

	if (isForward)
	{
		for (let pos = nStartPos; pos <= nEndPos; ++pos)
		{
			if (RunContent(pos))
				return true;
		}
	}
	else
	{
		for (let pos = nEndPos; pos >= nStartPos; --pos)
		{
			if (RunContent(pos))
				return true;
		}
	}

	return false;
};
Paragraph.prototype.CheckSelectedRunContent = function(fCheck)
{
	if (!this.Selection.Use)
		return false;

	let oStartPos = this.Get_ParaContentPos(true, true, false);
	let oEndPos   = this.Get_ParaContentPos(true, false, false);

	if (oStartPos.Compare(oEndPos) > 0)
	{
		let oTemp = oStartPos;
		oStartPos = oEndPos;
		oEndPos   = oTemp;
	}

	return this.CheckRunContent(fCheck, oStartPos, oEndPos, false);
};
/**
* Check signature lines are present in the content and send asc_onAddSignature event
 */
Paragraph.prototype.CheckSignatureLinesOnAdd = function()
{
	this.CheckRunContent(
		function(oRun)
		{
			if (!(oRun instanceof AscCommonWord.ParaRun))
				return;

			for (var nPos = 0, nCount = oRun.Content.length; nPos < nCount; ++nPos)
			{
				var oItem = oRun.Content[nPos];
				if (oItem.Type === para_Drawing)
				{
					oItem.CheckSignatureLineOnAdd();
				}
			}

		}
	);
};

/**
 * Process the complex fields of this paragraph
 */
Paragraph.prototype.ProcessComplexFields = function()
{
	if(!this.bFromDocument)
	{
		return;
	}
	let complexFields = new AscWord.ParagraphComplexFieldStack();
	complexFields.resetPage(this, 0);

	for (var nPos = 0, nCount = this.Content.length; nPos < nCount; ++nPos)
	{
		this.Content[nPos].ProcessComplexFields(complexFields);
	}
};
Paragraph.prototype.GetStartPageForRecalculate = function(nPageAbs)
{
	var nPagesCount = this.GetPagesCount();
	var nCurPage    = -1;
	for (var nPageIndex = 0; nPageIndex < nPagesCount; ++nPageIndex)
	{
		var nTempPageAbs = this.GetAbsolutePage(nPageIndex);
		if (nTempPageAbs === nPageAbs)
		{
			nCurPage = nPageIndex;
			break;
		}
	}

	if (-1 === nCurPage)
		return nPageAbs;

	// If the given page has 2 lines or fewer, then the calculation should start from the previous page
	while (this.Pages[nCurPage].EndLine - this.Pages[nCurPage].StartLine <= 1)
	{
		if (0 === nCurPage)
			break;

		nCurPage--;
	}

	return this.GetAbsolutePage(nCurPage);
};
/**
 * Check whether a move mark falls into the selection
 * @param isStart {boolean}
 * @param [isCheckTo=true] {boolean} whether to check the moved text or the deleted one
 * @returns {string | null}
 */
Paragraph.prototype.CheckTrackMoveMarkInSelection = function(isStart, isCheckTo)
{
	if (undefined === isCheckTo)
		isCheckTo = true;

	if (!this.IsSelectionUse())
		return null;

	function private_CheckMarkDirection(oMark)
	{
		return ((isCheckTo && !oMark.IsFrom()) || (!isCheckTo && oMark.IsFrom()));
	}

	var nStartPos = this.Selection.StartPos < this.Selection.EndPos ? this.Selection.StartPos : this.Selection.EndPos;
	var nEndPos   = this.Selection.StartPos < this.Selection.EndPos ? this.Selection.EndPos : this.Selection.StartPos;

	if (isStart)
	{
		if (para_RevisionMove === this.Content[nStartPos].GetType())
		{
			if (private_CheckMarkDirection(this.Content[nStartPos]) && this.Content[nStartPos].IsStart())
				return this.Content[nStartPos].GetMarkId();
			else
				return null;
		}

		var nPos = nStartPos;
		while (this.Content[nPos].IsSelectionEmpty())
		{
			nPos++;

			if (nPos > nEndPos)
				break;

			if (para_RevisionMove === this.Content[nPos].GetType())
			{
				if (private_CheckMarkDirection(this.Content[nPos]) && this.Content[nPos].IsStart())
					return this.Content[nPos].GetMarkId();
				else
					return null;
			}
		}


		if (this.Content[nStartPos].IsSelectedFromStart())
		{
			nPos = nStartPos - 1;
			while (nPos >= 0 && para_RevisionMove !== this.Content[nPos].GetType() && this.Content[nPos].IsEmpty())
			{
				nPos--;
			}

			if (nPos < 0)
			{
				var oPrevElement = this.Get_DocumentPrev();
				if (oPrevElement && oPrevElement.IsParagraph())
				{
					var oLastRun = oPrevElement.GetParaEndRun();
					var oMark    = oLastRun.GetLastTrackMoveMark();
					if (oMark && private_CheckMarkDirection(oMark) && oMark.IsStart())
						return oMark.GetMarkId();
				}
			}
			else if (para_RevisionMove === this.Content[nPos].GetType() && private_CheckMarkDirection(this.Content[nPos]) && this.Content[nPos].IsStart())
			{
				return this.Content[nPos].GetMarkId();
			}
		}
	}
	else
	{
		if (para_RevisionMove === this.Content[nEndPos].GetType())
		{
			if (private_CheckMarkDirection(this.Content[nEndPos]) && !this.Content[nEndPos].IsStart())
				return this.Content[nEndPos].GetMarkId();
			else
				return null;
		}

		var nPos = nEndPos;
		while (this.Content[nPos].IsSelectionEmpty())
		{
			nPos--;

			if (nPos < nStartPos)
				break;

			if (para_RevisionMove === this.Content[nPos].GetType())
			{
				if (private_CheckMarkDirection(this.Content[nPos]) && !this.Content[nPos].IsStart())
					return this.Content[nPos].GetMarkId();
				else
					return null;
			}
		}

		if (this.Content[nEndPos].IsSelectedToEnd())
		{
			nPos = nEndPos + 1;
			while (nPos < this.Content.length && para_RevisionMove !== this.Content[nPos].GetType() && this.Content[nPos].IsEmpty())
			{
				nPos++;
			}

			if (nPos < this.Content.length && para_RevisionMove === this.Content[nPos].GetType() && private_CheckMarkDirection(this.Content[nPos]) && !this.Content[nPos].IsStart())
			{
				return this.Content[nPos].GetMarkId();
			}
			else if (this.Selection_CheckParaEnd())
			{
				var oLastRun = this.GetParaEndRun();
				var oMark    = oLastRun.GetLastTrackMoveMark();
				if (oMark && private_CheckMarkDirection(oMark) && !oMark.IsStart())
					return oMark.GetMarkId();
			}
		}
	}

	return null;
};
/**
 * Clear the paragraph content, leaving exactly 1 empty paragraph in it
 * @param {boolean} [isClearRun=true]
 */
Paragraph.prototype.MakeSingleRunParagraph = function(isClearRun)
{
	if (this.Content.length <= 1)
	{
		this.AddToContent(0, new ParaRun(this, false), true);
	}
	else if (this.Content.length > 2 || para_Run !== this.Content[0].Type)
	{
		this.RemoveFromContent(0, this.Content.length - 1, true);
		this.AddToContent(0, new ParaRun(this, false), true);
	}

	var oRun = this.Content[0];

	if (false !== isClearRun)
		oRun.ClearContent();

	return oRun;
};
Paragraph.prototype.Document_Is_SelectionLocked = function(CheckType)
{
	var oState = null;
	if (this.IsApplyToAll())
	{
		oState = this.SaveSelectionState();
		this.SelectAll();
	}

	var isSelectionUse = this.IsSelectionUse();
	var arrContentControls = this.GetSelectedContentControls();
	for (var nIndex = 0, nCount = arrContentControls.length; nIndex < nCount; ++nIndex)
	{
		let cc = arrContentControls[nIndex];
		if (!(cc instanceof AscWord.CInlineLevelSdt) || this !== cc.GetParagraph())
		{
			// Check the types for which the element containing this control will be deleted
			if (CheckType !== AscCommon.changestype_Paragraph_AddText
				&& CheckType !== AscCommon.changestype_Remove
				&& CheckType !== AscCommon.changestype_Delete
				&& CheckType !== AscCommon.changestype_Document_Content
				&& CheckType !== AscCommon.changestype_Paragraph_Content)
				continue;
			
			if (Asc.c_oAscSdtLockType.SdtLocked === cc.GetContentControlLock() || Asc.c_oAscSdtLockType.SdtContentLocked === cc.GetContentControlLock())
				AscCommon.CollaborativeEditing.Add_CheckLock(true);
		}
		else if (cc.IsSelectionUse() === isSelectionUse)
		{
			cc.Document_Is_SelectionLocked(CheckType);
		}
	}

	// A check for a special case when we move text from a paragraph into itself. In such a situation we need to
	// check not only the selected part, but also the place where the insertion/move happens.
	if (this.NearPosArray.length > 0)
	{
		var ParaState = this.GetSelectionState();
		this.RemoveSelection();
		this.Set_ParaContentPos(this.NearPosArray[0].NearPos.ContentPos, true, -1, -1);
		arrContentControls = this.GetSelectedContentControls();

		for (var nIndex = 0, nCount = arrContentControls.length; nIndex < nCount; ++nIndex)
		{
			if (false === arrContentControls[nIndex].IsSelectionUse())
				arrContentControls[nIndex].Document_Is_SelectionLocked(CheckType);
		}

		this.SetSelectionState(ParaState, 0);
	}

	var bCheckContentControl = false;
	switch ( CheckType )
	{
		case AscCommon.changestype_Paragraph_Content:
		case AscCommon.changestype_Paragraph_Properties:
		case AscCommon.changestype_Paragraph_AddText:
		case AscCommon.changestype_Paragraph_TextProperties:
		case AscCommon.changestype_ContentControl_Add:
		case AscCommon.changestype_Document_Content:
		case AscCommon.changestype_Document_Content_Add:
		case AscCommon.changestype_Image_Properties:
		{
			this.Lock.Check( this.Get_Id() );
			bCheckContentControl = true;
			break;
		}
		case AscCommon.changestype_Remove:
		{
			// If we have no selection, and the cursor is at the start, we must check in the same order in which
			// the checks go when deleting in the Internal_Remove_Backward command.
			if ( true != this.Selection.Use && true == this.IsCursorAtBegin() )
			{
				var Pr = this.Get_CompiledPr2(false).ParaPr;
				if ( undefined != this.GetNumPr() || Math.abs(Pr.Ind.FirstLine) > 0.001 || Math.abs(Pr.Ind.Left) > 0.001 )
				{
					// Only the current paragraph needs to be checked, and that will be done further on
				}
				else
				{
					var Prev = this.Get_DocumentPrev();
					if ( null != Prev && type_Paragraph === Prev.GetType() )
						Prev.Lock.Check( Prev.Get_Id() );
				}
			}
			// If there is a selection, and the paragraph mark fell into the selection (and the paragraph is not selected entirely)
			else if ( true === this.Selection.Use )
			{
				var StartPos = this.Selection.StartPos;
				var EndPos   = this.Selection.EndPos;

				if ( StartPos > EndPos )
				{
					var Temp = EndPos;
					EndPos   = StartPos;
					StartPos = Temp;
				}

				if ( EndPos >= this.Content.length - 1 && StartPos > this.Internal_GetStartPos() )
				{
					var Next = this.Get_DocumentNext();
					if ( null != Next && type_Paragraph === Next.GetType() )
						Next.Lock.Check( Next.Get_Id() );
				}
			}

			this.Lock.Check( this.Get_Id() );
			bCheckContentControl = true;
			break;
		}
		case AscCommon.changestype_Delete:
		{
			// If we have no selection, and the cursor is at the end, we must check the next element
			if ( true != this.Selection.Use && true === this.IsCursorAtEnd() )
			{
				var Next = this.Get_DocumentNext();
				if ( null != Next && type_Paragraph === Next.GetType() )
					Next.Lock.Check( Next.Get_Id() );
			}
			// If there is a selection, and the paragraph mark fell into the selection and the paragraph is not selected entirely
			else if ( true === this.Selection.Use )
			{
				var StartPos = this.Selection.StartPos;
				var EndPos   = this.Selection.EndPos;

				if ( StartPos > EndPos )
				{
					var Temp = EndPos;
					EndPos   = StartPos;
					StartPos = Temp;
				}

				if ( EndPos >= this.Content.length - 1 && StartPos > this.Internal_GetStartPos() )
				{
					var Next = this.Get_DocumentNext();
					if ( null != Next && type_Paragraph === Next.GetType() )
						Next.Lock.Check( Next.Get_Id() );
				}
			}

			this.Lock.Check( this.Get_Id() );
			bCheckContentControl = true;
			break;
		}
		case AscCommon.changestype_Document_SectPr:
		case AscCommon.changestype_Table_Properties:
		case AscCommon.changestype_Table_RemoveCells:
		{
			AscCommon.CollaborativeEditing.Add_CheckLock(true);
			break;
		}
	}

	if (oState)
		this.LoadSelectionState(oState);

	if (bCheckContentControl && this.Parent && this.Parent.CheckContentControlEditingLock)
		this.Parent.CheckContentControlEditingLock();
};
/**
 * Get the NearestPos by the current position
 * @return {NearestPos}
 */
Paragraph.prototype.GetCurrentAnchorPosition = function()
{
	var oNearPos = {
		Paragraph  : this,
		ContentPos : this.Get_ParaContentPos(false, false),
		transform  : this.Get_ParentTextTransform()
	};

	this.Check_NearestPos(oNearPos);
	return oNearPos;
};
/**
 * Save the selection state
 * @returns {CParagraphSelectionState}
 */
Paragraph.prototype.SaveSelectionState = function()
{
	var oState = new CParagraphSelectionState();

	oState.Selection.Use            = this.Selection.Use;
	oState.Selection.Start          = this.Selection.Start;
	oState.Selection.Flag           = this.Selection.Flag;
	oState.Selection.StartManually  = this.Selection.StartManually;
	oState.Selection.EndManually    = this.Selection.EndManually;
	oState.Selection.StartBehindEnd = this.Selection.StartBehindEnd;

	oState.CurPos.X          = this.CurPos.X;
	oState.CurPos.Y          = this.CurPos.Y;
	oState.CurPos.ContentPos = this.CurPos.ContentPos;
	oState.CurPos.Line       = this.CurPos.Line;
	oState.CurPos.Range      = this.CurPos.Range;
	oState.CurPos.RealX      = this.CurPos.RealX;
	oState.CurPos.RealY      = this.CurPos.RealY;
	oState.CurPos.PagesPos   = this.CurPos.PagesPos;

	oState.ContentPos = this.Get_ParaContentPos(false, false, false);
	oState.StartPos   = this.Get_ParaContentPos(true, true, false);
	oState.EndPos     = this.Get_ParaContentPos(true, false, false);

	return oState;
};
/**
 * Load the selection state
 * @param {CParagraphSelectionState} oState
 */
Paragraph.prototype.LoadSelectionState = function(oState)
{
	this.RemoveSelection();

	this.Set_ParaContentPos(oState.ContentPos, false, -1, -1, false);

	if (oState.Selection.Use)
		this.Set_SelectionContentPos(oState.StartPos, oState.EndPos, false);

	this.Selection.Use            = oState.Selection.Use;
	this.Selection.Start          = oState.Selection.Start;
	this.Selection.Flag           = oState.Selection.Flag;
	this.Selection.StartManually  = oState.Selection.StartManually;
	this.Selection.EndManually    = oState.Selection.EndManually;
	this.Selection.StartBehindEnd = oState.Selection.StartBehindEnd;

	this.CurPos.X          = oState.CurPos.X;
	this.CurPos.Y          = oState.CurPos.Y;
	this.CurPos.ContentPos = oState.CurPos.ContentPos;
	this.CurPos.Line       = oState.CurPos.Line;
	this.CurPos.Range      = oState.CurPos.Range;
	this.CurPos.RealX      = oState.CurPos.RealX;
	this.CurPos.RealY      = oState.CurPos.RealY;
	this.CurPos.PagesPos   = oState.CurPos.PagesPos;
};
/**
 * This function starts tracking an array of given positions inside the paragraph
 * @param {Array} arrContentPositions
 */
Paragraph.prototype.TrackContentPositions = function(arrContentPositions)
{
	var oLogicDocument = this.GetLogicDocument();
	if (oLogicDocument)
		oLogicDocument.TrackDocumentPositions(arrContentPositions);
};
/**
 * Update the position
 * @param {Array} arrContentPositions
 */
Paragraph.prototype.RefreshContentPositions = function(arrContentPositions)
{
	var oLogicDocument = this.GetLogicDocument();
	if (oLogicDocument)
	{
		oLogicDocument.RefreshDocumentPositions(arrContentPositions);
		for (var nIndex = 0, nCount = arrContentPositions.length; nIndex < nCount; ++nIndex)
		{
			var isFind = false;
			var oPosition = arrContentPositions[nIndex];
			for (var nPos = 0, nLen = oPosition.length; nPos < nLen; ++nPos)
			{
				if (oPosition[nPos].Class === this)
				{
					arrContentPositions[nIndex] = oPosition.slice(nPos);
					isFind = true;
					break;
				}
			}

			if (!isFind)
				arrContentPositions[nIndex] = null;
		}
	}
};
Paragraph.prototype.UpdateLineNumbersInfo = function()
{
	if (this.IsCountLineNumbers() && this.Parent && this.LogicDocument && this.LogicDocument === this.Parent.GetDocumentContentForRecalcInfo())
	{
		var nIndex  = this.GetIndex();
		var oSectPr = this.Get_SectPr();

		if (!oSectPr || !oSectPr.HaveLineNumbers())
		{
			this.LineNumbersInfo = null;
			return;
		}

		var nRestart = oSectPr.GetLineNumbersRestart();

		var nStartLineNum = 0;
		var oPrevParagraph = this.Parent.GetPrevParagraphForLineNumbers(nIndex, nRestart === Asc.c_oAscLineNumberRestartType.NewSection);
		if (oPrevParagraph)
		{
			var nPrevLinesCount = oPrevParagraph.GetLineNumbersInfo(Asc.c_oAscLineNumberRestartType.NewPage === oPrevParagraph.Get_SectPr().GetLineNumbersRestart());
			if (nPrevLinesCount > 0)
				nStartLineNum = nPrevLinesCount;

			if (nRestart === Asc.c_oAscLineNumberRestartType.NewPage && oPrevParagraph.GetAbsolutePage(oPrevParagraph.GetPagesCount() - 1) !== this.GetAbsolutePage(0))
				nStartLineNum = 0;
		}


		this.LineNumbersInfo = new CParagraphLineNumbersInfo(nStartLineNum);
	}
	else
	{
		this.LineNumbersInfo = null;
	}
};
Paragraph.prototype.GetLineNumbersInfo = function(isNewPage)
{
	if (!this.LineNumbersInfo || this.Pages.length <= 0 || this.Lines.length <= 0)
		return -1;

	if (isNewPage && this.Pages.length > 1)
	{
		var nPageAbs    = this.GetAbsolutePage(this.Pages.length - 1);
		var nLinesCount = this.Pages[this.Pages.length - 1].EndLine - this.Pages[this.Pages.length - 1].StartLine + 1;

		var nCurPage = this.Pages.length - 2;
		while (nCurPage >= 0)
		{
			if (nPageAbs !== this.GetAbsolutePage(nCurPage))
				break;

			if (0 === nCurPage)
				nLinesCount += this.LineNumbersInfo.StartNum;

			nLinesCount += this.Pages[nCurPage].EndLine - this.Pages[nCurPage].StartLine + 1;

			nCurPage--;
		}

		return nLinesCount;
	}
	else
	{
		return this.LineNumbersInfo.StartNum + this.Lines.length;
	}
};
/**
 * Whether the line numbers of this paragraph are taken into account
 * @returns {boolean}
 */
Paragraph.prototype.IsCountLineNumbers = function()
{
	var oPrev = this.Get_DocumentPrev();
	return (this.IsInline() && (!this.Get_SectionPr() || !this.IsEmpty() || (oPrev && oPrev.IsParagraph() && undefined !== oPrev.Get_SectionPr())) && !this.IsSuppressLineNumbers());
};
/**
 * Check whether the cursor is in a special form
 * @returns {boolean}
 */
Paragraph.prototype.IsCursorInSpecialForm = function()
{
	var nPos = -1;
	if (this.Selection.Use && this.Selection.StartPos === this.Selection.EndPos)
		nPos = this.Selection.EndPos;
	else if (!this.Selection.Use)
		nPos = this.CurPos.ContentPos;

	if (-1 === nPos)
		return false;

	var oElement = this.Content[nPos];
	return (oElement && oElement instanceof CInlineLevelSdt && oElement.IsForm())
};
Paragraph.prototype.GetInnerForm = function()
{
	var nIndex = -1;
	var nCount = this.Content.length - 1; // TODO: ParaEnd
	for (var nPos = 0; nPos < nCount; ++nPos)
	{
		if (this.Content[nPos] instanceof CInlineLevelSdt)
		{
			if (-1 === nIndex && this.Content[nPos].IsForm())
				nIndex = nPos;
			else
				return null;
		}
		else if (!(this.Content[nPos] instanceof ParaRun) || !this.Content[nPos].IsEmpty())
		{
			return null;
		}
	}

	return (-1 !== nIndex ? this.Content[nIndex] : null);
};
Paragraph.prototype.IsInFixedForm = function()
{
	var oShape = this.Parent ? this.Parent.Is_DrawingShape(true) : null;
	if (oShape && oShape.isForm())
		return true;

	return false;
};
Paragraph.prototype.GetParentShape = function()
{
	let shape = this.Parent ? this.Parent.Is_DrawingShape(true) : null;
	return shape;
};
Paragraph.prototype.CalculateTextToTable = function(oEngine)
{
	oEngine.OnStartParagraph();

	for (var nIndex = 0, nCount = this.Content.length - 1; nIndex < nCount; ++nIndex)
	{
		if (this.Content[nIndex].IsSolid())
			continue;

		this.Content[nIndex].CalculateTextToTable(oEngine);
	}

	oEngine.OnEndParagraph(this);
};
Paragraph.prototype.AddCheckBoxToStartPos = function(oCheckBoxPr)
{
	this.CheckOrAddSpaceAtStartPos(false);

	this.MoveCursorToStartPos();

	let oTextPr = this.GetDirectTextPr();
	let oCC = this.AddContentControl(c_oAscSdtLevelType.Inline);
	if (!oCC)
		return null;

	if (!oCheckBoxPr)
		oCheckBoxPr = new AscWord.CSdtCheckBoxPr();

	oCC.ApplyCheckBoxPr(oCheckBoxPr, oTextPr);
	oCC.MoveCursorToStartPos();

	return oCC;
};
Paragraph.prototype.CheckOrAddSpaceAtStartPos = function(isAddToEmpty)
{
	this.RemoveSelection();
	this.MoveCursorToStartPos();

	var oRunElements = new CParagraphRunElements(this.Get_ParaContentPos(this.Selection.Use, false, false), 1, null);
	this.GetNextRunElements(oRunElements);

	let arrElements = oRunElements.GetElements();
	let oFirstRunElement = null;
	for (let nIndex = 0, nCount = arrElements.length; nIndex < nCount; ++nIndex)
	{
		let oCurElement = arrElements[nIndex];
		if (!oCurElement.IsDrawing() || oCurElement.IsInline())
		{
			oFirstRunElement = oCurElement;
			break;
		}
	}

	if (oFirstRunElement
		&& !oFirstRunElement.IsSpace()
		&& !oFirstRunElement.IsTab()
		&& !oFirstRunElement.IsDrawing()
		&& (!oFirstRunElement.IsParaEnd() || isAddToEmpty))
	{
		this.Add(new AscWord.CRunSpace());
	}
};
Paragraph.prototype.CheckTextShape = function()
{
	// TODO: Need to check that all characters are collected
};
Paragraph.prototype.IsEmptyBetweenClasses = function(class1, class2)
{
	let pos1 = this.GetPosByElement(class1);
	let pos2 = this.GetPosByElement(class2);

	if (!pos1 || !pos2)
		return false;

	if (pos1.IsPartOf(pos2) || pos2.IsPartOf(pos1))
		return true;

	if (pos1.Compare(pos2) > 0)
	{
		let temp = class1;
		class1   = class2;
		class2   = temp;
	}

	let startPos = pos1.Copy();
	class1.Get_EndPos(false, startPos, startPos.GetDepth() + 1);

	let endPos = pos2.Copy();
	class2.Get_StartPos(endPos, endPos.GetDepth() + 1);

	let state = this.SaveSelectionState();

	this.RemoveSelection();

	this.Selection.Use = true;
	this.SetSelectionContentPos(startPos, endPos);

	let result = this.IsSelectionEmpty(true);

	this.LoadSelectionState(state);
	return result;
};
Paragraph.prototype.SelectFotMath = function()
{
	this.Selection.Use            = true;
	this.Selection.Start          = false;
	this.Selection.StartManually  = false;
	this.Selection.EndManually    = false;
	this.Selection.StartBehindEnd = false;
	this.Selection.StartPos       = this.CurPos.ContentPos;
	this.Selection.EndPos         = this.CurPos.ContentPos;
	
	this.Document_SetThisElementCurrent(false);
}
Paragraph.prototype.getLayoutFontSizeCoefficient = function()
{
	let logicDocument = this.GetLogicDocument();
	if (!logicDocument || !logicDocument.IsDocumentEditor())
		return 1;
	
	let shape   = this.GetParentShape();
	let drawing = shape ? shape.GetParaDrawing() : null;
	if (drawing)
		return drawing.GetScaleCoefficient();
	
	// TODO: In MSWord in read mode the font size outside a table is not scaled, but is reduced together with the table itself
	//       for us it was decided for now to scale the text in tables and outside tables the same way
	// if (this.IsTableCellContent())
	// 	return this.getLayoutScaleCoefficient();
	
	return logicDocument.GetDocumentLayout().GetFontScale();
};
Paragraph.prototype.isRtlDirection = function()
{
	// for pdf forms
	if (Asc.editor.isPdfEditor()) {
		if (this.Parent && this.Parent.ParentPDF) {
			if (this.Parent.ParentPDF.IsRTL()) {
				return true;
			}
			else {
				return false;
			}
		}
	}

	return !!this.Get_CompiledPr2(false).ParaPr.Bidi;
};
Paragraph.prototype.GetAllAnnotationMarks = function(marks)
{
	if (!marks)
		marks = [];
	
	for (let i = 0; i < this.Content.length; ++i)
	{
		this.Content[i].GetAllAnnotationMarks(marks);
	}
	return marks;
};

Paragraph.prototype.asc_getText = function()
{
	var sText = "";
	if(this.GetReviewType() !== reviewtype_Remove)
	{
		var oNumPr = this.GetNumPr();
		var nLvl = oNumPr && oNumPr.Lvl;
		var nIndex;
		if(nLvl !== undefined && nLvl !== null)
		{
			for(nIndex = 0; nIndex < nLvl; ++nIndex)
			{
				sText += " ";
			}
		}
		sText += this.GetNumberingTextWithSuffix();
	}
	sText += this.GetText();
	return sText;
};
Paragraph.prototype.asc_canAddRefToCaptionText = Paragraph.prototype.CanAddRefAfterSEQ;
//export
Paragraph.prototype["asc_getText"]                = Paragraph.prototype.asc_getText;
Paragraph.prototype["asc_canAddRefToCaptionText"] = Paragraph.prototype.asc_canAddRefToCaptionText;



var pararecalc_0_All  = 0;
var pararecalc_0_None = 1;


function CParaRecalcInfo()
{
	this.Recalc_0_Type = pararecalc_0_All;
	this.SpellCheck    = false;
	this.ShapeText     = true;
	this.HyphenateText = false;
}

CParaRecalcInfo.prototype =
{
    Set_Type_0 : function(Type)
    {
        this.Recalc_0_Type = Type;
    }
};
CParaRecalcInfo.prototype.NeedSpellCheck = function()
{
	this.SpellCheck = true;
};
CParaRecalcInfo.prototype.NeedShapeText = function()
{
	this.ShapeText = true;
};
CParaRecalcInfo.prototype.NeedHyphenateText = function()
{
	this.HyphenateText = true;
};

function CDocumentBounds(Left, Top, Right, Bottom)
{
    this.Bottom = Bottom;
    this.Left   = Left;
    this.Right  = Right;
    this.Top    = Top;
}

CDocumentBounds.prototype.CopyFrom = function(Bounds)
{
    if (!Bounds)
        return;

    this.Bottom = Bounds.Bottom;
    this.Left   = Bounds.Left;
    this.Right  = Bounds.Right;
    this.Top    = Bounds.Top;
};
CDocumentBounds.prototype.Shift = function(Dx, Dy)
{
    this.Bottom += Dy;
    this.Top    += Dy;
    this.Left   += Dx;
    this.Right  += Dx;
};
CDocumentBounds.prototype.Compare = function(Other)
{
    if (Math.abs(Other.Bottom - this.Bottom) > 0.001 || Math.abs(Other.Top - this.Top) > 0.001 || Math.abs(Other.Left - this.Left) > 0.001 || Math.abs(Other.Right - this.Right))
        return false;

    return true;
};
CDocumentBounds.prototype.Reset = function()
{
    this.Bottom = 0;
    this.Left   = 0;
    this.Right  = 0;
    this.Top    = 0;
};
CDocumentBounds.prototype.Copy = function()
{
	return new CDocumentBounds(this.Left, this.Top, this.Right, this.Bottom);
};

AscWord.CDocumentBounds = CDocumentBounds;

function CParagraphPageEndInfo()
{
    this.Comments      = []; // Array of unclosed comments on this page
	this.ComplexFields = []; // Array of unclosed fields on this page
	this.PermRanges    = []; // Array of unclosed permitted areas

    this.RunRecalcInfo = null;
	this.RecalcId     = -1;
}
CParagraphPageEndInfo.prototype.Copy = function()
{
	var oInfo = new CParagraphPageEndInfo();

	for (let nIndex = 0, nCount = this.Comments.length; nIndex < nCount; ++nIndex)
	{
		oInfo.Comments.push(this.Comments[nIndex]);
	}

	for (let nIndex = 0, nCount = this.ComplexFields.length; nIndex < nCount; ++nIndex)
	{
		if (this.ComplexFields[nIndex].ComplexField.IsUse())
			oInfo.ComplexFields.push(this.ComplexFields[nIndex].Copy());
	}
	
	oInfo.PermRanges = this.PermRanges.slice();

	return oInfo;
};
CParagraphPageEndInfo.prototype.SetFromPRSI = function(PRSI)
{
	this.Comments      = PRSI.Comments;
	this.ComplexFields = PRSI.ComplexFields;
	this.PermRanges    = PRSI.PermRanges;
};
CParagraphPageEndInfo.prototype.GetComplexFields = function()
{
	var arrComplexFields = [];
	for (var nIndex = 0, nCount = this.ComplexFields.length; nIndex < nCount; ++nIndex)
	{
		arrComplexFields[nIndex] = this.ComplexFields[nIndex].Copy();
	}
	return arrComplexFields;
};
CParagraphPageEndInfo.prototype.GetComments = function()
{
	return this.Comments;
};
CParagraphPageEndInfo.prototype.GetPermRanges = function()
{
	return this.PermRanges;
};
CParagraphPageEndInfo.prototype.IsEqual = function(oEndInfo)
{
	if (this.Comments.length !== oEndInfo.Comments.length
		|| this.ComplexFields.length !== oEndInfo.ComplexFields.length
		|| this.PermRanges.length !== oEndInfo.PermRanges.length)
		return false;

	for (let nIndex = 0, nCount = this.Comments.length; nIndex < nCount; ++nIndex)
	{
		if (this.Comments[nIndex] !== oEndInfo.Comments[nIndex])
			return false;
	}

	for (let nIndex = 0, nCount = this.ComplexFields.length; nIndex < nCount; ++nIndex)
	{
		if (!this.ComplexFields[nIndex].IsEqual(oEndInfo.ComplexFields[nIndex]))
			return false;
	}
	
	for (let index = 0, count = this.PermRanges.length; index < count; ++index)
	{
		if (this.PermRanges[index] !== oEndInfo.PermRanges[index])
			return false;
	}
	
	return true;
};
CParagraphPageEndInfo.prototype.CheckRecalcId = function(recalcId)
{
	return this.RecalcId === recalcId;
};
CParagraphPageEndInfo.prototype.SetRecalcId = function(recalcId)
{
	this.RecalcId = recalcId;
};

function CParaPos(Range, Line, Page, Pos)
{
    this.Range = Range; // Number of the segment in the line
    this.Line  = Line;  // Line number
    this.Page  = Page;  // Page number
    this.Pos   = Pos;   // Position in the common array
}
CParaPos.prototype.IsValid = function(oParagraph)
{
	if (-1 === this.Line)
		return false;

	return (oParagraph.Lines[this.Line] && oParagraph.Lines[this.Line].Ranges[this.Range]);
};


// used in Internal_Draw_3 and Internal_Draw_5
function CParaDrawingRangeLinesElement(y0, y1, x0, x1, w, r, g, b, a, Additional, Additional2)
{
    this.y0 = y0;
    this.y1 = y1;
    this.x0 = x0;
    this.x1 = x1;
    this.w  = w;
    this.r  = r;
    this.g  = g;
    this.b  = b;
	this.a  = a;

    this.Additional   = Additional;
    this.Additional2  = Additional2;
    this.Intermediate = [];
}

function CParaDrawingRangeLines()
{
    this.Elements = [];
}

CParaDrawingRangeLines.prototype =
{
    Clear : function()
    {
        this.Elements = [];
    },

    Add : function (y0, y1, x0, x1, w, r, g, b, Additional, Additional2)
    {
        this.Elements.push( new CParaDrawingRangeLinesElement(y0, y1, x0, x1, w, r, g, b, 255, Additional, Additional2) );
    },
	
	// TODO: Unite Add and addWithAlpha methods
	addWithAlpha : function(y0, y1, x0, x1, w, r, g, b, a, Additional, Additional2)
	{
		this.Elements.push(new CParaDrawingRangeLinesElement(y0, y1, x0, x1, w, r, g, b, a, Additional, Additional2));
	},

    Get_Next : function(isSaveIntermediate)
    {
        var Count = this.Elements.length;
        if ( Count <= 0 )
            return null;

        // We join starting from the end, so that it is easier to trim the array
        var Element = this.Elements[Count - 1];
        Count--;

        while ( Count > 0 )
        {
            var PrevEl = this.Elements[Count - 1];

            if (this.private_CanUnionElements(PrevEl, Element))
            {
				if (isSaveIntermediate)
					Element.Intermediate.push(Element.x0);

                Element.x0 = PrevEl.x0;
                Count--;
            }
            else
			{
				break;
			}
        }

        this.Elements.length = Count;

        return Element;
    },
	
	getNext : function(saveIntermediate)
	{
		return this.Get_Next(saveIntermediate);
	},

    Get_NextForward : function()
    {
        var Count = this.Elements.length;
        if (Count <= 0)
            return null;

        var Element = this.Elements[0];
        var Pos = 1;

        while (Pos < Count)
        {
            var NextEl = this.Elements[Pos];

            if (this.private_CanUnionElements(NextEl, Element))
            {
                Element.x1 = NextEl.x1;
                Pos++;
            }
            else
                break;
        }

        this.Elements.splice(0, Pos);
        return Element;
    },

    private_CanUnionElements : function(PrevEl, Element)
	{
		if (Math.abs(PrevEl.y0 - Element.y0) < 0.001
			&& Math.abs(PrevEl.y1 - Element.y1) < 0.001
			&& Math.abs(PrevEl.x1 - Element.x0) < 0.001
			&& Math.abs(PrevEl.w - Element.w) < 0.001
			&& PrevEl.r === Element.r
			&& PrevEl.g === Element.g
			&& PrevEl.b === Element.b
			&& PrevEl.a === Element.a)
		{
			if (undefined === PrevEl.Additional && undefined === Element.Additional)
				return true;

			if (undefined === PrevEl.Additional || undefined === Element.Additional)
				return false;

			if (undefined !== PrevEl.Additional.Active && PrevEl.Additional.Active === Element.Additional.Active)
			{
				if (!PrevEl.Additional.CommentId
					|| !Element.Additional.CommentId
					|| PrevEl.Additional.CommentId.length !== Element.Additional.CommentId.length)
					return false;

				for (var nIndex = 0, nCount = PrevEl.Additional.CommentId.length; nIndex < nCount; ++nIndex)
				{
					if (PrevEl.Additional.CommentId[nIndex] !== Element.Additional.CommentId[nIndex])
						return false;
				}

				return true;
			}
			else if ((PrevEl.Additional instanceof AscWord.Shd) && (Element.Additional instanceof AscWord.Shd))
			{
				return Element.Additional.IsEqual(PrevEl.Additional);
			}
			else if (undefined !== PrevEl.Additional.RunPr && true === Element.Additional.RunPr.Is_Equal(PrevEl.Additional.RunPr))
			{
				return true;
			}
			else if (undefined !== PrevEl.Additional.HyperlinkCF)
			{
				return (PrevEl.Additional.HyperlinkCF === Element.Additional.HyperlinkCF);
			}
			else if (undefined !== PrevEl.Additional.Comb)
			{
				return false;
				return (PrevEl.Additional.Comb === Element.Additional.Comb
					&& Math.abs(PrevEl.Additional.Y - Element.Additional.Y) < 0.001
					&& Math.abs(PrevEl.Additional.H - Element.Additional.H) < 0.001
					&& PrevEl.Additional.Form === Element.Additional.Form);
			} else if (PrevEl.Additional.TextDrawer && Element.Additional.TextDrawer) {
				const oPrevTextInfo = PrevEl.Additional.TextDrawer;
				if (oPrevTextInfo.SplitType === null) {
					return true;
				}
				const oCurTextInfo = Element.Additional.TextDrawer;
				const bIsSplitByWords = oPrevTextInfo.SplitType === AscFormat.ITERATEDATA_TYPE_WORD;
				const bPrevText = !oPrevTextInfo.TextElement || oPrevTextInfo.TextElement.IsText() || oPrevTextInfo.TextElement.IsMathText();
				const bNextText = !oCurTextInfo.TextElement || oCurTextInfo.TextElement.IsText() || oCurTextInfo.TextElement.IsMathText();
				if (bIsSplitByWords) {
					return bPrevText === bNextText;
				}
				return !(bPrevText || bNextText);
			}

			return false;
		}

		return false;
	},

    Correct_w_ForUnderline : function()
    {
        var Count = this.Elements.length;
        if ( Count <= 0 )
            return;

        var CurElements = [];
        for ( var Index = 0; Index < Count; Index++ )
        {
            var Element = this.Elements[Index];
            var CurCount = CurElements.length;

            if ( 0 === CurCount )
                CurElements.push( Element );
            else
            {
                var PrevEl = CurElements[CurCount - 1];

                if ( Math.abs( PrevEl.y0 - Element.y0 ) < 0.001 && Math.abs( PrevEl.y1 - Element.y1 ) < 0.001 && Math.abs( PrevEl.x1 - Element.x0 ) < 0.001)
                {
                    // Compare the line thicknesses
                    if ( Element.w > PrevEl.w )
                    {
                        for ( var Index2 = 0; Index2 < CurCount; Index2++ )
                            CurElements[Index2].w = Element.w;
                    }
                    else
                        Element.w = PrevEl.w;

                    CurElements.push( Element );
                }
                else
                {
                    CurElements.length = 0;
                    CurElements.push( Element );
                }
            }
        }
    }
};
function CParaDrawingRangeHorizontalLines()
{
	CParaDrawingRangeLines.call(this);
	
	this.y = 0;
	this.w = 0;
}
CParaDrawingRangeHorizontalLines.prototype = Object.create(CParaDrawingRangeLines.prototype);
CParaDrawingRangeHorizontalLines.prototype.constructor = CParaDrawingRangeHorizontalLines;
CParaDrawingRangeHorizontalLines.prototype.set = function(y, w)
{
	this.y = y;
	this.w = w;
};
CParaDrawingRangeHorizontalLines.prototype.Add = function(x0, x1, color, additional, additional2)
{
	return CParaDrawingRangeLines.prototype.Add.call(this, this.y, this.y, x0, x1, this.w, color.r, color.g, color.b, additional, additional2);
};


function CParagraphCurPos()
{
	this.X           = 0;
	this.Y           = 0;
	this.ContentPos  = 0;  // The nearest position in the content (between elements)
	this.Line        = -1;
	this.Range       = -1;
	this.RealX       = 0;  // cursor position, without taking the placement of letters into account
	this.RealY       = 0;  // this is relevant for the up and down keys
	this.PagesPos    = 0;  // position in the this.Pages array
}

function CParagraphSelection()
{
    this.Start     = false;
    this.Use       = false;
    this.StartPos  = 0;
    this.EndPos    = 0;
    this.Flag      = selectionflag_Common;
	
	this.StartLine  = -1;
	this.StartRange = -1;
	this.EndLine    = -1;
	this.EndRange   = -1;

    this.StartManually  = true; // true - via Selection_SetStart, false - via Selection_SetBegEnd
    this.EndManually    = true; // true - via Selection_SetEnd, false - via Selection_SetBegEnd
	this.StartBehindEnd = false;
}

CParagraphSelection.prototype =
{
    Set_StartPos : function(Pos1, Pos2)
    {
        this.StartPos  = Pos1;
    },

    Set_EndPos : function(Pos1, Pos2)
    {
        this.EndPos  = Pos1;
    }
};

function CComplexFieldStatePos(oComplexField, isFieldCode)
{
	this.FieldCode    = undefined !== isFieldCode ? isFieldCode : true;
	this.ComplexField = oComplexField ? oComplexField : null;
}
CComplexFieldStatePos.prototype.Copy = function()
{
	return new CComplexFieldStatePos(this.ComplexField, this.FieldCode);
};
CComplexFieldStatePos.prototype.SetFieldCode = function(isFieldCode)
{
	this.FieldCode = isFieldCode;
};
CComplexFieldStatePos.prototype.IsFieldCode = function()
{
	return this.FieldCode;
};
CComplexFieldStatePos.prototype.IsEqual = function(oState)
{
	return (this.FieldCode === oState.FieldCode
		&& this.ComplexField
		&& oState.ComplexField
		&& this.ComplexField.GetBeginChar() === oState.ComplexField.GetBeginChar());
};
CComplexFieldStatePos.prototype.IsShowFieldCode = function()
{
	let beginChar = this.ComplexField ? this.ComplexField.GetBeginChar() : null;
	return beginChar ? beginChar.IsShowFieldCode() : null;
};

//----------------------------------------------------------------------------------------------------------------------
// Classes for working with the cursor
//----------------------------------------------------------------------------------------------------------------------

// A common class for finding the cursor position to the left/right/the start and end of a word, etc.
function CParagraphSearchPos()
{
    this.Pos   = new AscWord.CParagraphContentPos(); // The sought position
    this.Found = false;                              // Found or not

    this.Line  = -1;
    this.Range = -1;

	this.Stage         = 0; // Stage numbers for searching for the start and end of a word
	this.Shift         = false;
	this.Punctuation   = false;
	this.First         = true;
	this.UpdatePos     = false;
	this.ComplexFields = [];

	this.ForSelection = false;
	this.CheckAnchors = false;
	this.TrimSpaces   = false; // When searching for the position of the end of a word, if false - we search together with the spaces, true - we search for the exact end of the word
}
CParagraphSearchPos.prototype.Reset = function()
{
	this.Pos.Reset();

	this.Found         = false;
	this.Line          = -1;
	this.Range         = -1;
	this.Stage         = 0;
	this.Shift         = false;
	this.Punctuation   = false;
	this.First         = true;
	this.UpdatePos     = false;
	this.ComplexFields = [];
};
CParagraphSearchPos.prototype.SetCheckAnchors = function(bCheck)
{
	this.CheckAnchors = bCheck;
};
CParagraphSearchPos.prototype.IsCheckAnchors = function()
{
	return this.CheckAnchors;
};
CParagraphSearchPos.prototype.ProcessComplexFieldChar = function(nDirection, oFieldChar)
{
	if (!oFieldChar || !oFieldChar.IsUse())
		return;

	if (nDirection > 0)
	{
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
	}
	else
	{
		var oComplexField = oFieldChar.GetComplexField();
		if (oFieldChar.IsEnd())
		{
			this.ComplexFields.push(new CComplexFieldStatePos(oComplexField, false));
		}
		else if (oFieldChar.IsSeparate())
		{
			for (var nIndex = 0, nCount = this.ComplexFields.length; nIndex < nCount; ++nIndex)
			{
				if (oComplexField === this.ComplexFields[nIndex].ComplexField)
				{
					this.ComplexFields[nIndex].SetFieldCode(true);
					break;
				}
			}
		}
		else if (oFieldChar.IsBegin())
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
	}
};
CParagraphSearchPos.prototype.InitComplexFields = function(arrComplexFields)
{
	this.ComplexFields = arrComplexFields;
};
CParagraphSearchPos.prototype.isComplexField = function()
{
	return (this.ComplexFields.length > 0);
};
CParagraphSearchPos.prototype.isComplexFieldCode = function()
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
CParagraphSearchPos.prototype.isHiddenComplexFieldPart = function()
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
CParagraphSearchPos.prototype.isComplexFieldValue = function()
{
	if (!this.isComplexField() || this.isComplexFieldCode())
		return false;

	return true;
};
CParagraphSearchPos.prototype.isHiddenComplexField = function()
{
	for (var nIndex = 0, nCount = this.ComplexFields.length; nIndex < nCount; ++nIndex)
	{
		if (this.ComplexFields[nIndex].ComplexField.IsHidden())
			return true;
	}

	return false;
};
CParagraphSearchPos.prototype.SetTrimSpaces = function(isTrim)
{
	this.TrimSpaces = isTrim;
};
CParagraphSearchPos.prototype.IsTrimSpaces = function(isTrim)
{
	return this.TrimSpaces;
};
CParagraphSearchPos.prototype.IsFound = function()
{
	return this.Found;
};
CParagraphSearchPos.prototype.GetPos = function()
{
	return this.Pos;
};

//----------------------------------------------------------------------------------------------------------------------
// Classes for working with the selection
//----------------------------------------------------------------------------------------------------------------------
function CParagraphDrawSelectionRange()
{
    this.StartX    = 0;
    this.W         = 0;

    this.StartY    = 0;
    this.H         = 0;

    this.FindStart = true;
    this.Draw      = true;
}

//----------------------------------------------------------------------------------------------------------------------
//
//----------------------------------------------------------------------------------------------------------------------
function CParagraphCheckSplitPageOnPageBreak(oPageBreakItem, oLogicDocument)
{
    this.PageBreak = oPageBreakItem;
    this.FindPB    = true;

    this.SplitPageBreakAndParaMark = oLogicDocument ? oLogicDocument.IsSplitPageBreakAndParaMark() : false;
}
CParagraphCheckSplitPageOnPageBreak.prototype.IsSplitPageBreakAndParaMark = function()
{
	return this.SplitPageBreakAndParaMark;
};
CParagraphCheckSplitPageOnPageBreak.prototype.IsFindPageBreak = function()
{
	return this.FindPB;
};
CParagraphCheckSplitPageOnPageBreak.prototype.CheckPageBreakItem = function(oRunItem)
{
	if (oRunItem === this.PageBreak)
	{
		this.FindPB                  = false;
		this.PageBreak.Flags.NewLine = true;
	}
};

function CParagraphGetText()
{
    this.Text = "";

    this.BreakOnNonText 	= true;
	this.ParaSeparator      = undefined;
	this.Numbering			= false;
	this.Math				= false;
	this.TabSymbol			= undefined;
	this.NewLineSeparator	= undefined;
}
CParagraphGetText.prototype.AddText = function(sText)
{
	if (null !== this.Text)
		this.Text += sText;
};
CParagraphGetText.prototype.SetBreakOnNonText = function(bValue)
{
	this.BreakOnNonText = bValue;
};
CParagraphGetText.prototype.SetParaSeparator = function(separator)
{
	this.ParaSeparator = separator;
};
CParagraphGetText.prototype.SetParaNewLineSeparator = function(sValue)
{
	this.NewLineSeparator = sValue;
};
CParagraphGetText.prototype.SetParaNumbering = function(bValue)
{
	this.Numbering = bValue;
};
CParagraphGetText.prototype.SetParaMath = function(bValue)
{
	this.Math = bValue;
};
CParagraphGetText.prototype.SetParaTabSymbol = function(sValue)
{
	this.TabSymbol = sValue;
};
CParagraphGetText.prototype.SetTableCellSeparator = function(sValue)
{
	this.TableCellSeparator = sValue;
};
CParagraphGetText.prototype.SetTableRowSeparator = function(sValue)
{
	this.TableRowSeparator = sValue;
};

function CParagraphNearPos()
{
    this.NearPos = null;
    this.Classes = [];
}

function CParagraphElementNearPos()
{
    this.NearPos = null;
    this.Depth   = 0;
}

function CParagraphDrawingLayout(Drawing, Paragraph, X, Y, Line, Range, Page)
{
    this.Paragraph = Paragraph;
    this.Drawing   = Drawing;
    this.Line      = Line;
    this.Range     = Range;
    this.Page      = Page;
    this.X         = X;
    this.Y         = Y;
    this.LastW     = 0;

    this.Layout    = false;
}

function CParagraphGetDropCapText()
{
    this.Runs  = [];
    this.Text  = [];
    this.Mixed = false;
    this.Check = true;
}

//----------------------------------------------------------------------------------------------------------------------
//
//----------------------------------------------------------------------------------------------------------------------

// TODO: This class is used for heterogeneous objects: runs, fields, comments. Because of this there are
//       a lot of stubs in the checks. We need to make a common base one and create a separate one for each class without stubs. In addition,
//       working with the Lines array should be common here and in those classes where it is used
function CRunRecalculateObject(StartLine, StartRange)
{
    this.StartLine   = StartLine;
    this.StartRange  = StartRange;
    this.Lines       = [];
    this.Content     = [];

    this.MathInfo    = null;
}

CRunRecalculateObject.prototype =
{
    Save_Lines : function(Obj, Copy)
    {
        if ( true === Copy )
        {
            var Lines = Obj.Lines;
            var Count = Obj.Lines.length;
            for ( var Index = 0; Index < Count; Index++ )
                this.Lines[Index] = Lines[Index];
        }
        else
        {
            this.Lines = Obj.Lines;
        }
    },

    Save_Content : function(Obj, Copy)
    {
        var Content = Obj.Content;
        var ContentLen = Content.length;
        for ( var Index = 0; Index < ContentLen; Index++ )
        {
            this.Content[Index] = Content[Index].SaveRecalculateObject(Copy);
        }
    },

    Save_MathInfo: function(Obj, Copy)
    {
        this.MathInfo = Obj.Save_MathInfo(Copy);
    },

    Load_Lines : function(Obj)
    {
        Obj.StartLine  = this.StartLine;
        Obj.StartRange = this.StartRange;
        Obj.Lines      = this.Lines;
    },

    Load_Content : function(Obj)
    {
        var Count = Obj.Content.length;
        for ( var Index = 0; Index < Count; Index++ )
        {
            Obj.Content[Index].LoadRecalculateObject( this.Content[Index] );
        }
    },

    Load_MathInfo: function(Obj)
    {
        Obj.Load_MathInfo(this.MathInfo);
    },

	SaveRunContent : function(oRun, isCopy)
	{
		// For a Comb form we do not need to save the text state, since it must all be independent of the position
		if (oRun.GetTextForm() && oRun.GetTextForm().IsComb())
			return;

		for (var nIndex = 0, nIndex2 = 0, nCount = oRun.Content.length; nIndex < nCount; ++nIndex)
		{
			var oItem = oRun.Content[nIndex];
			if (oItem.IsNeedSaveRecalculateObject())
				this.Content[nIndex2++] = oItem.SaveRecalculateObject(isCopy);
		}
	},

	LoadRunContent : function(oRun)
	{
		if (oRun.GetTextForm() && oRun.GetTextForm().IsComb())
			return;

		for (var nIndex = 0, nIndex2 = 0, nCount = oRun.Content.length; nIndex < nCount; ++nIndex)
		{
			var oItem = oRun.Content[nIndex];
			if (oItem.IsNeedSaveRecalculateObject())
				oItem.LoadRecalculateObject(this.Content[nIndex2++]);
		}
	},

    Get_DrawingFlowPos : function(FlowPos)
    {
        var Count = this.Content.length;
        for ( var Index = 0, Index2 = 0; Index < Count; Index++ )
        {
            var Item = this.Content[Index];

            if ( para_Drawing === Item.Type && undefined !== Item.FlowPos )
                FlowPos.push( Item.FlowPos );
        }
    },

    Compare : function(_CurLine, _CurRange, OtherLinesInfo)
    {
        var OLI = para_Math === OtherLinesInfo.Type ? OtherLinesInfo.Root : OtherLinesInfo;

        if(para_Math === OtherLinesInfo.Type && OtherLinesInfo.CompareMathInfo(this.MathInfo) == false /*this.WrapState !== OtherLinesInfo.GetCurrentWrapState()*/)
        {
            return false;
        }

        var CurLine = _CurLine - this.StartLine;
        var CurRange = ( 0 === CurLine ? _CurRange - this.StartRange : _CurRange );

        // A special stub for elements such as a comment
        if ( ( 0 === this.Lines.length || 0 === this.LinesLength ) && ( 0 === OLI.Lines.length || 0 === OLI.LinesLength ) )
            return true;

        // stub for single-line contents
        if(OLI.Type == para_Math_Content && OLI.bOneLine == true)
            return true;

        if ( this.StartLine !== OLI.StartLine || this.StartRange !== OLI.StartRange || CurLine < 0 || CurLine >= this.private_Get_LinesCount() || CurLine >= OLI.protected_GetLinesCount() || CurRange < 0 || CurRange >= this.private_Get_RangesCount(CurLine) || CurRange >= OLI.protected_GetRangesCount(CurLine) )
            return false;


        var ThisSP = this.private_Get_RangeStartPos(CurLine, CurRange);
        var ThisEP = this.private_Get_RangeEndPos(CurLine, CurRange);

        var OtherSP = OLI.protected_GetRangeStartPos(CurLine, CurRange);
        var OtherEP = OLI.protected_GetRangeEndPos(CurLine, CurRange);

        if ( ThisSP !== OtherSP || ThisEP !== OtherEP )
            return false;

		var ContentLen = this.Content.length;
		var StartPos = ThisSP;
		var EndPos   = Math.min( ContentLen - 1, ThisEP );

		if (para_Run === OLI.Type)
		{
			return this.CheckRun(OLI, StartPos, EndPos);
		}
		else
		{
			if (((OLI.Content === undefined || para_Run === OLI.Type || para_Math_Run === OLI.Type) && this.Content.length > 0)
				|| (OLI.Content !== undefined && para_Run !== OLI.Type && para_Math_Run !== OLI.Type && OLI.Content.length !== this.Content.length))
				return false;

			for (var CurPos = StartPos; CurPos <= EndPos; CurPos++)
			{
				if (false === this.Content[CurPos].Compare(_CurLine, _CurRange, OLI.Content[CurPos]))
					return false;
			}
		}

        return true;
    },

	CheckRun : function(oRun, nStartPos, nEndPos)
	{
		for (let nPos = nStartPos; nPos < nEndPos; ++nPos)
		{
			let oItem = oRun.GetElement(nPos);
			if (oItem.IsNeedSaveRecalculateObject() && !oItem.IsText())
				return false;
		}

		return true;
	},

    private_Get_RangeOffset : function(LineIndex, RangeIndex)
    {
        return (1 + this.Lines[0] + this.Lines[1 + LineIndex] + RangeIndex * 2);
    },

    private_Get_RangeStartPos : function(LineIndex, RangeIndex)
    {
        return this.Lines[this.private_Get_RangeOffset(LineIndex, RangeIndex)];
    },

    private_Get_RangeEndPos : function(LineIndex, RangeIndex)
    {
        return this.Lines[this.private_Get_RangeOffset(LineIndex, RangeIndex) + 1];
    },

    private_Get_LinesCount : function()
    {
        return this.Lines[0];
    },

    private_Get_RangesCount : function(LineIndex)
    {
        if (LineIndex === this.Lines[0] - 1)
            return (this.Lines.length - this.Lines[1 + LineIndex]) / 2;
        else
            return (this.Lines[1 + LineIndex + 1] - this.Lines[1 + LineIndex]) / 2;
    }
};

function CParagraphRunElements(ContentPos, Count, arrTypes, isReverse)
{
    this.ContentPos = ContentPos;
    this.Elements   = [];
    this.Count      = Count + 1; // Add 1 to check that the edge of the paragraph has been reached
    this.Types      = arrTypes ? arrTypes : [];
    this.End        = false;
	this.Reverse    = undefined !== isReverse ? isReverse : false;

	this.BreakBadType        = false; // Whether we finish the search upon finding unsuitable types
	this.BreakDifferentClass = false; // Whether we finish the search upon reaching an element located in a class other than this.StartClass
	this.BreakMath           = false;
	this.SkipMath            = true;  // TODO: Doing it this way temporarily

	this.CurContentPos        = new AscWord.CParagraphContentPos();
	this.SaveContentPositions = false;
	this.ContentPositions     = [];

	this.StartClass  = null;  // The parent class for the first run from which we start the check
}
/**
 * Update the current position
 * @param nPos {number}
 * @param nDepth {number}
 */
CParagraphRunElements.prototype.UpdatePos = function(nPos, nDepth)
{
	this.CurContentPos.Update(nPos, nDepth);
};
/**
 * Stop at an unsuitable type
 * @param {boolean} isBreak
 */
CParagraphRunElements.prototype.SetBreakOnBadType = function(isBreak)
{
	this.BreakBadType = isBreak;
};
/**
 * Set if we need to stop when a math equation is encountered
 * @param {boolean} isBreak
 */
CParagraphRunElements.prototype.SetBreakOnMath = function(isBreak)
{
	this.BreakMath = isBreak;
};
/**
 * Check if we need to stop on math equation
 */
CParagraphRunElements.prototype.IsBreakOnMath = function()
{
	return this.BreakMath;
};
/**
 * Stop upon getting into another class
 * @param isBreak
 */
CParagraphRunElements.prototype.SetBreakOnDifferentClass = function(isBreak)
{
	this.BreakDifferentClass = isBreak;
};
/**
 * Whether to save the positions of the elements
 * @param isSave {boolean}
 */
CParagraphRunElements.prototype.SetSaveContentPositions = function(isSave)
{
	this.SaveContentPositions = isSave;
};
/**
 * Get the array of element positions
 * @returns {Array}
 */
CParagraphRunElements.prototype.GetContentPositions = function()
{
	return this.ContentPositions;
};
/**
 * Check the run element by type
 * @param nType
 * @returns {boolean}
 */
CParagraphRunElements.prototype.CheckType = function(nType)
{
	if (this.Types.length <= 0)
		return true;

	for (var nIndex = 0, nCount = this.Types.length; nIndex < nCount; ++nIndex)
	{
		if (nType === this.Types[nIndex])
			return true;
	}

	return false;
};
/**
 * Add this element
 * @param oElement {AscWord.CRunElementBase}
 * @param oRun {ParaRun}
 */
CParagraphRunElements.prototype.Add = function(oElement, oRun)
{
	if (oRun && oRun.GetParent() !== this.StartClass && this.BreakDifferentClass)
	{
		this.Count = 0;
		this.End   = false;
		return;
	}

	if (this.CheckType(oElement.Type))
	{
		if (1 === this.Count)
		{
			this.Count = 0;
			this.End   = false;
		}
		else
		{
			this.private_Add(oElement);
			this.Count--;
			this.End = true;
		}
	}
	else if (this.BreakBadType)
	{
		this.Count = 0;
		this.End   = false;
	}
};
CParagraphRunElements.prototype.private_Add = function(oElement)
{
	if (this.Reverse)
	{
		if (this.SaveContentPositions)
			this.ContentPositions.splice(0, 0, this.CurContentPos.Copy());

		this.Elements.splice(0, 0, oElement);
	}
	else
	{
		if (this.SaveContentPositions)
			this.ContentPositions.push(this.CurContentPos.Copy());

		this.Elements.push(oElement);
	}
};
/**
 * Whether the collection of elements is finished
 * @returns {boolean}
 */
CParagraphRunElements.prototype.IsEnoughElements = function()
{
	return (this.Count <= 0);
};
/**
 * Check whether we have reached the end of the paragraph
 * @returns {boolean}
 */
CParagraphRunElements.prototype.IsEnd = function()
{
	return this.End;
};
/**
 * Get the list of elements
 * @returns {Array}
 */
CParagraphRunElements.prototype.GetElements = function()
{
	return this.Elements;
};
/**
 * Set the starting class
 * @param oClass
 */
CParagraphRunElements.prototype.SetStartClass = function(oClass)
{
	this.StartClass = oClass;
};
/**
 * Check the class
 * @param oClass
 */
CParagraphRunElements.prototype.CheckClass = function(oClass)
{
	if (oClass !== this.StartClass)
	{
		if (this.BreakDifferentDepth)
			this.Count = 0;
	}
};
/**
 * Whether we skip mathematical formulas
 * @param {boolean} isSkip
 */
CParagraphRunElements.prototype.SetSkipMath = function(isSkip)
{
	this.SkipMath = isSkip;
};
/**
 * @returns {boolean}
 */
CParagraphRunElements.prototype.IsSkipMath = function()
{
	return this.SkipMath;
};
/**
 * Stops the collection process
 * @param isEnd {boolean}
 */
CParagraphRunElements.prototype.Stop = function(isEnd)
{
	this.End   = isEnd ? isEnd : false;
	this.Count = 0;
};

function CParagraphStatistics(Stats)
{
    this.Stats          = Stats;
    this.EmptyParagraph = true;
    this.Word           = false;

    this.Symbol  = false;
    this.Space   = false;
    this.NewWord = false;

    // inside a word of a tracked insertion or deletion
    this.AddedWord   = false;
    this.DeletedWord = false;
}

function CParagraphMinMaxContentWidth()
{
    this.bWord        = false;
    this.nWordLen     = 0;
    this.nSpaceLen    = 0;
    this.nMinWidth    = 0;
    this.nMaxWidth    = 0;
    this.nCurMaxWidth = 0;
    this.nMaxHeight    = 0;
    this.nEndHeight    = 0;
}

CParagraphMinMaxContentWidth.prototype.addLetter = function(width)
{
	if (!this.bWord)
	{
		this.bWord    = true;
		this.nWordLen = 0;
	}
	
	this.nWordLen += width;
	this.nCurMaxWidth += width;
};

function CParagraphRangeVisibleWidth()
{
    this.End = false;
    this.W   = 0;
}

function CParagraphMathRangeChecker()
{
    this.Math   = null; // The sought element
    this.Result = true; // If there are elements other than Math, then false, if not, then true
}

function CParagraphMathParaChecker()
{
    this.Found     = false;
    this.Result    = true;
    this.Direction = 0;
}
CParagraphMathParaChecker.prototype.SetDirection = function(nDirection)
{
	this.Direction = nDirection;
	this.Found     = false;
	this.Result    = true;
};
CParagraphMathParaChecker.prototype.IsStop = function()
{
	return this.Found;
};
CParagraphMathParaChecker.prototype.GetResult = function()
{
	return this.Result;
};


function CParagraphStartState(Paragraph)
{
    this.Pr = Paragraph.Pr.Copy();
    this.TextPr = Paragraph.TextPr;
    this.Content = [];
    for(var i = 0; i < Paragraph.Content.length; ++i)
    {
        this.Content.push(Paragraph.Content[i]);
    }
}

function CParagraphTabsCounter()
{
    this.Count = 0;
    this.Pos   = [];
}

function CParagraphRevisionsChangesChecker(Para, RevisionsManager)
{
    this.Paragraph        = Para;
    this.ParaId           = Para.GetId();
    this.RevisionsManager = RevisionsManager;
    this.ParaEndRun       = false;
    this.CheckOnlyTextPr  = 0;

    // Information block for adding/removing text
    this.AddRemove =
    {
        ChangeType : null,
		MoveType   : Asc.c_oAscRevisionsMove.NoMove,
        StartPos   : null,
        EndPos     : null,
        Value      : [],
        UserId     : "",
        UserName   : "",
        DateTime   : 0
    };

    // Information block for collecting text settings changes
    this.TextPr =
    {
        Pr       : null,
        StartPos : null,
        EndPos   : null,
        UserId   : "",
        UserName : "",
        DateTime : 0
    };
}
CParagraphRevisionsChangesChecker.prototype.FlushAddRemoveChange = function()
{
    var AddRemove = this.AddRemove;
    if (reviewtype_Add === AddRemove.ChangeType || reviewtype_Remove === AddRemove.ChangeType)
    {
        var Change = new CRevisionsChange();
        Change.SetType(reviewtype_Add === AddRemove.ChangeType ? c_oAscRevisionsChangeType.TextAdd : c_oAscRevisionsChangeType.TextRem);
        Change.SetElement(this.Paragraph);
        Change.put_Value(AddRemove.Value);
        Change.put_StartPos(AddRemove.StartPos);
        Change.put_EndPos(AddRemove.EndPos);
        Change.SetMoveType(AddRemove.MoveType);
        Change.SetUserId(AddRemove.UserId);
        Change.SetUserName(AddRemove.UserName);
        Change.SetDateTime(AddRemove.DateTime);
        this.RevisionsManager.AddChange(this.ParaId, Change);
    }

    AddRemove.ChangeType = null;
    AddRemove.StartPos   = null;
    AddRemove.EndPos     = null;
    AddRemove.Value      = [];
    AddRemove.UserId     = "";
    AddRemove.UserName   = "";
    AddRemove.DateTime   = 0;
};
CParagraphRevisionsChangesChecker.prototype.FlushTextPrChange = function()
{
    var TextPr = this.TextPr;
    if (null !== TextPr.Pr)
    {
        var Change = new CRevisionsChange();
        Change.put_Type(c_oAscRevisionsChangeType.TextPr);
        Change.put_Value(TextPr.Pr);
        Change.put_Paragraph(this.Paragraph);
        Change.put_StartPos(TextPr.StartPos);
        Change.put_EndPos(TextPr.EndPos);
        Change.put_UserId(TextPr.UserId);
        Change.put_UserName(TextPr.UserName);
        Change.put_DateTime(TextPr.DateTime);
        this.RevisionsManager.AddChange(this.ParaId, Change);
    }

    TextPr.Pr       = null;
    TextPr.StartPos = null;
    TextPr.EndPos   = null;
    TextPr.UserId   = "";
    TextPr.UserName = "";
    TextPr.DateTime = 0;

};
CParagraphRevisionsChangesChecker.prototype.AddReviewMoveMark = function(oMark, oParaContentPos)
{
	var oInfo = oMark.GetReviewInfo();

	var oChange = new CRevisionsChange();
	oChange.SetType(c_oAscRevisionsChangeType.MoveMark);
	oChange.SetElement(this.Paragraph);
	oChange.put_StartPos(oParaContentPos);
	oChange.put_EndPos(oParaContentPos);
	oChange.SetValue(oMark);
	oChange.SetUserId(oInfo.GetUserId());
	oChange.SetUserName(oInfo.GetUserName());
	oChange.SetDateTime(oInfo.GetDateTime());
	this.RevisionsManager.AddChange(this.ParaId, oChange);
};
CParagraphRevisionsChangesChecker.prototype.StartAddRemove = function(nChangeType, oContentPos, nMoveType)
{
    this.AddRemove.ChangeType = nChangeType;
    this.AddRemove.StartPos   = oContentPos.Copy();
    this.AddRemove.EndPos     = oContentPos.Copy();
    this.AddRemove.Value      = [];
    this.AddRemove.MoveType   = nMoveType;
};
CParagraphRevisionsChangesChecker.prototype.Set_AddRemoveEndPos = function(ContentPos)
{
    this.AddRemove.EndPos = ContentPos.Copy();
};
CParagraphRevisionsChangesChecker.prototype.Update_AddRemoveReviewInfo = function(ReviewInfo)
{
    if (ReviewInfo && this.AddRemove.DateTime <= ReviewInfo.GetDateTime())
    {
        this.AddRemove.UserId   = ReviewInfo.GetUserId();
        this.AddRemove.UserName = ReviewInfo.GetUserName();
        this.AddRemove.DateTime = ReviewInfo.GetDateTime();
    }
};
CParagraphRevisionsChangesChecker.prototype.Add_Text = function(Text)
{
    if (!Text || "" === Text)
        return;

    var Value = this.AddRemove.Value;
    var ValueLen = Value.length;
    if (ValueLen <= 0 || "string" !== typeof Value[ValueLen - 1])
    {
        Value.push("" + Text);
    }
    else
    {
        Value[ValueLen - 1] += Text;
    }
};
CParagraphRevisionsChangesChecker.prototype.Add_Math = function(MathElement)
{
    this.AddRemove.Value.push(c_oAscRevisionsObjectType.MathEquation);
};
CParagraphRevisionsChangesChecker.prototype.Add_Drawing = function(Drawing)
{
    if (Drawing)
    {
        var Type = Drawing.Get_ObjectType();
        switch (Type)
        {
            case AscDFH.historyitem_type_Chart:
            case AscDFH.historyitem_type_ChartSpace:
            {
                this.AddRemove.Value.push(c_oAscRevisionsObjectType.Chart);
                break;
            }
            case AscDFH.historyitem_type_ImageShape:
            case AscDFH.historyitem_type_Image:
            case AscDFH.historyitem_type_OleObject:
            {
                this.AddRemove.Value.push(c_oAscRevisionsObjectType.Image);
                break;
            }
            case AscDFH.historyitem_type_Shape:
            default:
            {
                this.AddRemove.Value.push(c_oAscRevisionsObjectType.Shape);
                break;
            }
        }
    }
};
CParagraphRevisionsChangesChecker.prototype.HavePrChange = function()
{
    return (null === this.TextPr.Pr ? false : true);
};
CParagraphRevisionsChangesChecker.prototype.ComparePrChange = function(PrChange)
{
    if (null === this.TextPr.Pr)
        return false;

    return this.TextPr.Pr.Is_Equal(PrChange);
};
CParagraphRevisionsChangesChecker.prototype.Start_PrChange = function(Pr, ContentPos)
{
    this.TextPr.Pr = Pr;
    this.TextPr.StartPos = ContentPos.Copy();
    this.TextPr.EndPos   = ContentPos.Copy();
};
CParagraphRevisionsChangesChecker.prototype.SetPrChangeEndPos = function(ContentPos)
{
    this.TextPr.EndPos = ContentPos.Copy();
};
CParagraphRevisionsChangesChecker.prototype.Update_PrChangeReviewInfo = function(ReviewInfo)
{
    if (ReviewInfo && this.TextPr.DateTime <= ReviewInfo.GetDateTime())
    {
        this.TextPr.UserId   = ReviewInfo.GetUserId();
        this.TextPr.UserName = ReviewInfo.GetUserName();
        this.TextPr.DateTime = ReviewInfo.GetDateTime();
    }
};
CParagraphRevisionsChangesChecker.prototype.Is_ParaEndRun = function()
{
    return this.ParaEndRun;
};
CParagraphRevisionsChangesChecker.prototype.SetParaEndRun = function()
{
    this.ParaEndRun = true;
};
CParagraphRevisionsChangesChecker.prototype.Begin_CheckOnlyTextPr = function()
{
    this.CheckOnlyTextPr++;
};
CParagraphRevisionsChangesChecker.prototype.End_CheckOnlyTextPr = function()
{
    this.CheckOnlyTextPr--;
};
CParagraphRevisionsChangesChecker.prototype.Is_CheckOnlyTextPr = function()
{
    return (0 === this.CheckOnlyTextPr ? false : true);
};
CParagraphRevisionsChangesChecker.prototype.Get_PrChangeUserId = function()
{
    return this.TextPr.UserId;
};
CParagraphRevisionsChangesChecker.prototype.IsStopAddRemoveChange = function(reviewType, reviewInfo)
{
	return (reviewType !== this.AddRemove.ChangeType
		|| (reviewtype_Common !== reviewType
			&& (reviewInfo.GetUserId() !== this.AddRemove.UserId
				|| (!reviewInfo.GetUserId() && reviewInfo.GetUserName() !== this.AddRemove.UserName)
				|| reviewInfo.GetMoveType() !== this.AddRemove.MoveType)));
};

function CParagraphSelectionState()
{
	this.ContentPos = new AscWord.CParagraphContentPos();
	this.StartPos   = new AscWord.CParagraphContentPos();
	this.EndPos     = new AscWord.CParagraphContentPos();

	this.Selection  = new CParagraphSelection();
	this.CurPos     = new CParagraphCurPos();
}

function CParagraphLineNumbersInfo(nStartLineNum)
{
	this.StartNum = undefined !== nStartLineNum ? nStartLineNum : -1;
}

//--------------------------------------------------------export----------------------------------------------------
/**
 * Is the text drawn with this transform closer to vertical than to horizontal (vertical table cells, text boxes
 * with vertical text or turned by about 90 degrees)?
 * @param {?AscCommon.CMatrix} transform
 * @returns {boolean}
 */
function IsVerticalTextTransform(transform)
{
	// the direction of a line on screen is (sx, shy)
	return !!(transform && Math.abs(transform.shy) > Math.abs(transform.sx));
}

/**
 * Turns an arrow key (37-40 = left, up, right, down on screen) into the arrow key in the text drawn with this
 * transform, so that the cursor moves the way the arrow points on screen.
 * @param {number} keyCode
 * @param {?AscCommon.CMatrix} transform
 * @returns {number}
 */
function GetArrowKeyCodeForTransform(keyCode, transform)
{
	if (!transform || keyCode < 37 || keyCode > 40)
		return keyCode;

	let dX = 37 === keyCode ? -1 : (39 === keyCode ? 1 : 0);
	let dY = 38 === keyCode ? -1 : (40 === keyCode ? 1 : 0);

	// on screen, the text runs along (sx, shy) and the lines follow each other along (shx, sy)
	let alongLine  = dX * transform.sx + dY * transform.shy;
	let acrossLine = dX * transform.shx + dY * transform.sy;

	if (Math.abs(alongLine) < 0.001 && Math.abs(acrossLine) < 0.001)
		return keyCode;

	if (Math.abs(alongLine) >= Math.abs(acrossLine))
		return alongLine > 0 ? 39 : 37;
	else
		return acrossLine > 0 ? 40 : 38;
}

window['AscCommonWord'] = window['AscCommonWord'] || {};
window['AscCommonWord'].UnknownValue = UnknownValue;
window['AscCommonWord'].type_Paragraph = type_Paragraph;

window['AscWord'].Paragraph = Paragraph;
window['AscWord'].IsVerticalTextTransform = IsVerticalTextTransform;
window['AscWord'].GetArrowKeyCodeForTransform = GetArrowKeyCodeForTransform;
window['AscWord'].CParagraphSearchPos = CParagraphSearchPos;
