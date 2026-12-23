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

/**
 * Interface for classes that work with headers/footers/autoshapes/footnotes
 * @param {CDocument} LogicDocument - Reference to the main document.
 * @constructor
 */
function CDocumentControllerBase(LogicDocument)
{
	this.LogicDocument   = LogicDocument;
	this.DrawingDocument = LogicDocument.Get_DrawingDocument();
}

/**
 * Get a reference to CDocument.
 * @returns {CDocument}
 */
CDocumentControllerBase.prototype.Get_LogicDocument = function()
{
	return this.LogicDocument;
};
/**
 * Get a reference to CDrawingDocument.
 * @returns {CDrawingDocument}
 */
CDocumentControllerBase.prototype.Get_DrawingDocument = function()
{
	return this.DrawingDocument;
};
/**
 * Whether this class is a controller for headers/footers.
 * @param {boolean} bReturnHdrFtr If true, then return a reference to the header/footer.
 * @returns {boolean | CHeaderFooter}
 */
CDocumentControllerBase.prototype.IsHdrFtr = function(bReturnHdrFtr)
{
	if (bReturnHdrFtr)
		return null;

	return false;
};
/**
 * Whether this class is a controller for footnotes
 * @param {boolean} bReturnFootnote If true, then return a reference to the header/footer
 * @returns {boolean | CFootEndnote}
 */
CDocumentControllerBase.prototype.IsFootnote = function(bReturnFootnote)
{
	if (bReturnFootnote)
		return null;

	return false;
};
/**
 * Whether this class is a controller for autoshapes.
 * @param {boolean} bReturnShape If true, then return a reference to the autoshape.
 * @returns {boolean | CShape}
 */
CDocumentControllerBase.prototype.Is_DrawingShape = function(bReturnShape)
{
	if (bReturnShape)
		return null;

	return false;
};
/**
 * Get the absolute page number from the relative one.
 * @param {number} CurPage
 * @returns {number}
 */
CDocumentControllerBase.prototype.GetAbsolutePage = function(CurPage)
{
	return CurPage;
};
/**
 * Get the absolute column number from the relative page number.
 * @param {number} CurPage
 * @returns {number}
 */
CDocumentControllerBase.prototype.GetAbsoluteColumn = function(CurPage)
{
	return 0;
};
/**
 * Check whether this class is the top one with respect to other DocumentContent classes, Document
 * @param {boolean} bReturnTopDocument If true, then return a reference to the document.
 * @returns {CDocument | CDocumentContent | null}
 */
CDocumentControllerBase.prototype.Is_TopDocument = function(bReturnTopDocument)
{
	if (bReturnTopDocument)
		return null;

	return false;
};
/**
 * Get a reference to the object that works with numbering.
 * @returns {AscWord.CNumbering}
 */
CDocumentControllerBase.prototype.Get_Numbering = function()
{
	return this.LogicDocument.Get_Numbering();
};
/**
 * Get a reference to the object that works with styles.
 * @returns {CStyles}
 */
CDocumentControllerBase.prototype.Get_Styles = function()
{
	return this.LogicDocument.Get_Styles();
};
/**
 * Get a reference to the table style for the paragraph.
 * @returns {null}
 */
CDocumentControllerBase.prototype.Get_TableStyleForPara = function()
{
	return null;
};
/**
 * Get a reference to the autoshape style for the paragraph.
 * @returns {null}
 */
CDocumentControllerBase.prototype.Get_ShapeStyleForPara = function()
{
	return null;
};
/**
 * Request the fill color.
 * @returns {null}
 */
CDocumentControllerBase.prototype.Get_TextBackGroundColor = function()
{
	return undefined;
};
/**
 * Whether this class is a cell.
 * @returns {false}
 */
CDocumentControllerBase.prototype.IsCell = function(isReturnCell)
{
	if (true === isReturnCell)
		return null;

	return false;
};
/**
 * Get the theme settings for the document.
 */
CDocumentControllerBase.prototype.Get_Theme = function()
{
	return this.LogicDocument.Get_Theme();
};
/**
 * Get the color map.
 */
CDocumentControllerBase.prototype.Get_ColorMap = function()
{
	return this.LogicDocument.Get_ColorMap();
};
/**
 * Request information about the end of the recalculation of the previous element.
 * @param CurElement
 * @returns {null}
 */
CDocumentControllerBase.prototype.GetPrevElementEndInfo = function(CurElement)
{
	return null;
};
/**
 * Get the current transformation.
 * @returns {null}
 */
CDocumentControllerBase.prototype.Get_ParentTextTransform = function()
{
	return null;
};
/**
 * This function comes from a table. It checks whether the table is calculated by content.
 * @returns {boolean}
 */
CDocumentControllerBase.prototype.Check_AutoFit = function()
{
	return false;
};
/**
 * This function is needed to update the information about the upcoming recalculation.
 */
CDocumentControllerBase.prototype.Refresh_RecalcData2 = function()
{
};
/**
 * Check whether we are in a table.
 * @param {boolean} bReturnTopTable - Whether an object or true/false is returned
 * @returns {boolean | CTable}
 */
CDocumentControllerBase.prototype.IsInTable = function(bReturnTopTable)
{
	if (true === bReturnTopTable)
		return null;

	return false;
};
/**
 * Check whether we are in an autoshape.
 * @param {boolean} bRetShape - whether an object or true/false is returned
 * @returns {boolean | ParaDrawing}
 */
CDocumentControllerBase.prototype.Is_DrawingShape = function(bRetShape)
{
	if (bRetShape === true)
	{
		return null;
	}
	return false;
};
/**
 * Get the start position for the given page.
 * @returns {{X: number, Y: number, XLimit: number, YLimit: number}}
 */
CDocumentControllerBase.prototype.GetPageContentFrame = function(pageAbs)
{
	return {X : 0, Y : 0, XLimit : 0, YLimit : 0};
};
/**
 * Set the current element in this class.
 * @param bUpdateStates
 * @param PageAbs
 * @param oClass - reference to the child class from which this function was called
 */
CDocumentControllerBase.prototype.Set_CurrentElement = function(bUpdateStates, PageAbs, oClass)
{
};
//----------------------------------------------------------------------------------------------------------------------
// Pure virtual functions
//----------------------------------------------------------------------------------------------------------------------
/**
 * Whether the cursor position can be updated.
 * @returns {boolean}
 */
CDocumentControllerBase.prototype.CanUpdateTarget = function(){return true;};
/**
 * Recalculate the current position.
 * @returns {{X: number, Y: number, Height: number, PageNum: number, Internal: {Line: number, Page: number, Range: number}, Transform: null}}
 */
CDocumentControllerBase.prototype.RecalculateCurPos = function(bUpdateX, bUpdateY, isUpdateTarget){return {X : 0, Y : 0, Height : 0, PageNum : 0, Internal : {Line : 0, Page : 0, Range : 0}, Transform : null};};
/**
 * Get the current page number.
 * @returns {number} -1 - means that the page number cannot be determined
 */
CDocumentControllerBase.prototype.GetCurPage = function(){return -1;};
/**
 * Add a new paragraph.
 * @param {boolean} bRecalculate - Whether to recalculate or not.
 * @param {boolean} bForceAdd    - Add the paragraph, skipping all kinds of checks such as for an empty paragraph with numbering.
 */
CDocumentControllerBase.prototype.AddNewParagraph = function(bRecalculate, bForceAdd){return false;};
/**
 * Add an inline image
 * @param {number} nW - width
 * @param {number} nH - height
 * @param oImage - reference to the image object
 * @param oGraphicObject - reference to the graphic object
 * @param {boolean} bFlow - inline object or "floating"
 */
CDocumentControllerBase.prototype.AddInlineImage = function(nW, nH, oImage, oGraphicObject, bFlow){};
/**
 * Add several images
 * @param {Array} aImages - array of objects of type CImage
 * */
CDocumentControllerBase.prototype.AddImages = function(aImages){};
/**
 * Add an OLE object.
 * @param nW
 * @param nH
 * @param nWidthPix
 * @param nHeightPix
 * @param oImage
 * @param oData
 * @param sApplicationId
 * @param bSelect
 * @param arrImagesForAddToHistory
 */
CDocumentControllerBase.prototype.AddOleObject = function(nW, nH, nWidthPix, nHeightPix, oImage, oData, sApplicationId, bSelect, arrImagesForAddToHistory)
{
	return null;
};
/**
 * Add a TextArt graphic object.
 * @param nStyle
 */
CDocumentControllerBase.prototype.AddTextArt = function(nStyle){};
/**
 * Insert a SignatureLine object
 * @param oSignatureDrawing
 */
CDocumentControllerBase.prototype.AddSignatureLine = function(oSignatureDrawing){};
/**
 * Return the values from the history
 * @param bNeedRecalculate
 */
CDocumentControllerBase.prototype.LoadChartData = function(bNeedRecalculate){};
/**
 * Edit the chart.
 * @param Chart
 */
CDocumentControllerBase.prototype.EditChart = function(Chart){};
/**
 * Update the chart.
 * @param Chart
 */
CDocumentControllerBase.prototype.UpdateChart = function(Chart){};
/**
 * Try to open the chart editor.
 * @param Chart
 */
CDocumentControllerBase.prototype.OpenChartEditor = function(){};
/**
 * Try to open the OLE table editor.
 * @param Chart
 */
CDocumentControllerBase.prototype.OpenOleEditor = function(){};
/**
 * Apply the chart settings.
 * @param ChartSettings
 */
CDocumentControllerBase.prototype.ApplyChartSettings = function(ChartSettings){};
/**
 * Get the chart settings.
 */
CDocumentControllerBase.prototype.GetChartSettings = function(){};
/**
 * Add an inline table
 * @param nCols
 * @param nRows
 * @param {number} [nMode=0] mode of adding a table inside a paragraph
 * @returns {?CTable}
 */
CDocumentControllerBase.prototype.AddInlineTable = function(nCols, nRows, nMode){return null;};
/**
 * Clear the formatting inside the selection
 * {boolean} [isClearParaPr=true] Whether to clear the paragraph settings
 * {boolean} [isClearTextPr=true] Whether to clear the text settings
 */
CDocumentControllerBase.prototype.ClearParagraphFormatting = function(isClearParaPr, isClearTextPr){};
/**
 * Add an element to the paragraph.
 * @param oItem
 * @param {boolean} bRecalculate - Whether to recalculate after this function is executed.
 */
CDocumentControllerBase.prototype.AddToParagraph = function(oItem, bRecalculate){};
/**
 * Delete the selected part of the document or, based on the cursor position.
 * @param {number} nDirection deletion direction
 * @param {boolean} isRemoveWholeElement {boolean} true: delete the elements entirely, false - Delete the content of the elements (if needed the content is replaced with a PlaceHolder)
 * @param {boolean} bRemoveOnlySelection - delete only by the selection
 * @param {boolean} bOnAddText - the deletion happens during the addition of text (a special type of deletion)
 * @param {boolean} isWord - perform deletion by words
 * @returns {boolean} Whether the deletion was performed.
 */
CDocumentControllerBase.prototype.Remove = function(nDirection, isRemoveWholeElement, bRemoveOnlySelection, bOnAddText, isWord){return true;};
/**
 * Get the physical position of the cursor on the page.
 */
CDocumentControllerBase.prototype.GetCursorPosXY = function(){return {X : 0, Y : 0};};
/**
 * Move the cursor to the start.
 * @param {boolean} AddToSelect - whether to add everything in between to the selection
 */
CDocumentControllerBase.prototype.MoveCursorToStartPos = function(AddToSelect){};
/**
 * Move the cursor to the end.
 * @param {boolean} AddToSelect - whether to add everything in between to the selection
 */
CDocumentControllerBase.prototype.MoveCursorToEndPos = function(AddToSelect){};
/**
 * Move the cursor left
 * @param {boolean} AddToSelect Whether to add the shift to the selection
 * @param {boolean} Word Whether to move by a whole word
 * @returns {boolean} Whether the move succeeded, or we reached the limit.
 */
CDocumentControllerBase.prototype.MoveCursorLeft = function(AddToSelect, Word){return false;};
/**
 * Move the cursor right
 * @param {boolean} AddToSelect Whether to add the shift to the selection
 * @param {boolean} Word Whether to move by a whole word
 * @param {boolean} FromPaste Whether this command came after a "paste"
 * @returns {boolean} Whether the move succeeded, or we reached the limit.
 */
CDocumentControllerBase.prototype.MoveCursorRight = function(AddToSelect, Word){return false;};
/**
 * Move the cursor up.
 * @param AddToSelect Whether to add the shift to the selection
 * @returns {boolean} Whether the move succeeded, or we reached the limit.
 */
CDocumentControllerBase.prototype.MoveCursorUp = function(AddToSelect){return false;};
/**
 * Move the cursor down.
 * @param AddToSelect Whether to add the shift to the selection
 * @returns {boolean} Whether the move succeeded, or we reached the limit.
 */
CDocumentControllerBase.prototype.MoveCursorDown = function(AddToSelect){return false;};
/**
 * Move the cursor to the end of the line.
 * @param AddToSelect Whether to add the shift to the selection
 * @returns {boolean} Whether the move succeeded, or we reached the limit.
 */
CDocumentControllerBase.prototype.MoveCursorToEndOfLine = function(AddToSelect){return false;};
/**
 * Move the cursor to the start of the line.
 * @param AddToSelect Whether to add the shift to the selection
 * @returns {boolean} Whether the move succeeded, or we reached the limit.
 */
CDocumentControllerBase.prototype.MoveCursorToStartOfLine = function(AddToSelect){return false;};
/**
 * Move the cursor to the given position on the page.
 * @param X
 * @param Y
 * @param PageAbs - absolute page number
 * @param AddToSelect Whether to add the shift to the selection
 */
CDocumentControllerBase.prototype.MoveCursorToXY = function(X, Y, PageAbs, AddToSelect){};
/**
 * Move the cursor to the next or previous cell.
 * @param {boolean} bNext
 */
CDocumentControllerBase.prototype.MoveCursorToCell = function(bNext){};
/**
 * Set the paragraph alignment.
 * @param Align - alignment type
 */
CDocumentControllerBase.prototype.SetParagraphAlign = function(Align){};
/**
 * Set the line spacing for the paragraph.
 * @param Spacing
 */
CDocumentControllerBase.prototype.SetParagraphSpacing = function (Spacing){};
/**
 * Set the paragraph tabs.
 * @param Tabs
 */
CDocumentControllerBase.prototype.SetParagraphTabs = function(Tabs){};
/**
 * Set the paragraph indents.
 * @param Ind
 */
CDocumentControllerBase.prototype.SetParagraphIndent = function(Ind){};
/**
 * Set the paragraph fill.
 * @param Shd
 */
CDocumentControllerBase.prototype.SetParagraphShd = function(Shd){};
/**
 * Set the paragraph style.
 * @param Name - style name
 */
CDocumentControllerBase.prototype.SetParagraphStyle = function(Name){};
/**
 * Set whether to apply the spacing between paragraphs of the same style.
 * @param {boolean} Value
 */
CDocumentControllerBase.prototype.SetParagraphContextualSpacing = function(Value){};
/**
 * Set the page break before the paragraph.
 * @param {boolean} Value
 */
CDocumentControllerBase.prototype.SetParagraphPageBreakBefore = function(Value){};
/**
 * Set whether the paragraph is unbreakable.
 * @param {boolean} Value
 */
CDocumentControllerBase.prototype.SetParagraphKeepLines = function(Value){};
/**
 * Set whether to detach this paragraph from the next one.
 * @param {boolean} Value
 */
CDocumentControllerBase.prototype.SetParagraphKeepNext = function(Value){};
/**
 * Set the handling of widow/orphan lines in the paragraph.
 * @param {boolean} Value
 */
CDocumentControllerBase.prototype.SetParagraphWidowControl = function(Value){};
/**
 * Set the paragraph borders
 * @param Borders
 */
CDocumentControllerBase.prototype.SetParagraphBorders = function(Borders){};
/**
 * Turn the paragraph into a frame (a floating paragraph).
 * @param FramePr
 * @param bDelete
 */
CDocumentControllerBase.prototype.SetParagraphFramePr = function(FramePr, bDelete){};
/**
 * Decrease or increase (by a special table) the font size in the paragraph.
 * @param {boolean} bIncrease
 */
CDocumentControllerBase.prototype.IncreaseDecreaseFontSize = function(bIncrease){};
/**
 * Decrease or increase (by a special table) the indents in the paragraph.
 * @param {boolean} bIncrease
 */
CDocumentControllerBase.prototype.IncreaseDecreaseIndent = function(bIncrease){};
/**
 * Set the settings for images.
 * @param Props
 */
CDocumentControllerBase.prototype.SetImageProps = function(Props){};
/**
 * Set the settings for tables.
 * @param Props
 */
CDocumentControllerBase.prototype.SetTableProps = function(Props){};
/**
 * Get the current paragraph settings.
 * @returns {CParaPr}
 */
CDocumentControllerBase.prototype.GetCalculatedParaPr = function(){var oParaPr = new CParaPr(); oParaPr.InitDefault(); return oParaPr};
/**
 * Get the current text settings.
 * @returns {CTextPr}
 */
CDocumentControllerBase.prototype.GetCalculatedTextPr = function(){var oTextPr = new CTextPr(); oTextPr.InitDefault(); return oTextPr};
/**
 * Get the direct paragraph settings.
 * @returns {CParaPr}
 */
CDocumentControllerBase.prototype.GetDirectParaPr = function(){var oParaPr = new CParaPr(); oParaPr.InitDefault(); return oParaPr};
/**
 * Get the direct text settings.
 * @returns {CTextPr}
 */
CDocumentControllerBase.prototype.GetDirectTextPr = function(){var oTextPr = new CTextPr(); oTextPr.InitDefault(); return oTextPr};
/**
 * Remove the selection.
 * @param bNoCheckDrawing
 */
CDocumentControllerBase.prototype.RemoveSelection = function(bNoCheckDrawing){};
/**
 * Check whether the selection is empty.
 * @returns {boolean}
 */
CDocumentControllerBase.prototype.IsSelectionEmpty = function(bCheckHidden){return true;};
/**
 * Draw the selection on the given page.
 * @param PageAbs
 */
CDocumentControllerBase.prototype.DrawSelectionOnPage = function(PageAbs){};
/**
 * Get the selection boundaries.
 * @returns {*}
 */
CDocumentControllerBase.prototype.GetSelectionBounds = function(){return null;};
/**
 * Check whether a table is currently being moved.
 * @returns {boolean}
 */
CDocumentControllerBase.prototype.IsMovingTableBorder = function(){return false;};
/**
 * Check whether the given position falls into the selection.
 * @param X
 * @param Y
 * @param PageAbs
 * @param NearPos
 * @returns {boolean}
 */
CDocumentControllerBase.prototype.CheckPosInSelection = function(X, Y, PageAbs, NearPos){return false;};
/**
 * Select all the content.
 */
CDocumentControllerBase.prototype.SelectAll = function(){};
/**
 * Get the selected content.
 * @param SelectedContent
 */
CDocumentControllerBase.prototype.GetSelectedContent = function(SelectedContent){};
/**
 * Update the cursor appearance.
 */
CDocumentControllerBase.prototype.UpdateCursorType = function(X, Y, PageAbs, MouseEvent){};
/**
 * Paste formatting.
 * @param TextPr
 * @param ParaPr
 */
CDocumentControllerBase.prototype.PasteFormatting = function(oData){};
/**
 * Check whether a selection is currently in use.
 * @returns {boolean}
 */
CDocumentControllerBase.prototype.IsSelectionUse = function(){return false;};
/**
 * Check whether numbering is currently selected
 * @returns {boolean}
 */
CDocumentControllerBase.prototype.IsNumberingSelection = function(){return false;};
/**
 * Check whether it is specifically text that is selected right now.
 * @returns {boolean}
 */
CDocumentControllerBase.prototype.IsTextSelectionUse = function(){return false;};
/**
 * Get the XY of the current position.
 * @returns {{X: number, Y: number}}
 */
CDocumentControllerBase.prototype.GetCurPosXY = function(){return {X : 0, Y : 0};};
/**
 * Get the selected text.
 * @param {boolean} bClearText
 * @param {object} oPr
 * @returns {String}
 */
CDocumentControllerBase.prototype.GetSelectedText = function(bClearText, oPr){return "";};
/**
 * Get the current paragraph.
 * @returns {?Paragraph}
 */
CDocumentControllerBase.prototype.GetCurrentParagraph = function(bIgnoreSelection, arrSelectedParagraphs, oPr){return null};
/**
 * Get the stack of tables that we are in
 * @param arrTables
 * @return {CTable[]}
 */
CDocumentControllerBase.prototype.GetCurrentTablesStack = function(arrTables) {return arrTables ? arrTables : [];};
/**
 * Collect information about the selected part of the document.
 * @param oInfo
 */
CDocumentControllerBase.prototype.GetSelectedElementsInfo = function(oInfo){};
/**
 * Add a table row.
 * @param bBefore
 * @param {number} [nCount = 1]
 */
CDocumentControllerBase.prototype.AddTableRow = function(bBefore, nCount){};
/**
 * Add a table column.
 * @param bBefore
 * @param {number} [nCount = 1]
 */
CDocumentControllerBase.prototype.AddTableColumn = function(bBefore, nCount){};
/**
 * Delete a table row.
 */
CDocumentControllerBase.prototype.RemoveTableRow = function(){};
/**
 * Delete a table column.
 */
CDocumentControllerBase.prototype.RemoveTableColumn = function(){};
/**
 * Merge table cells.
 */
CDocumentControllerBase.prototype.MergeTableCells = function(){};
/**
 * Split table cells.
 */
CDocumentControllerBase.prototype.SplitTableCells = function(Cols, Rows){};
/**
 * Delete table cells
 */
CDocumentControllerBase.prototype.RemoveTableCells = function(){};
/**
 * Delete the table.
 */
CDocumentControllerBase.prototype.RemoveTable = function(){};
/**
 * Select the table or a part of it.
 * @param Type selection type
 */
CDocumentControllerBase.prototype.SelectTable = function(Type){};
/**
 * Check whether we can merge table cells.
 * @returns {boolean}
 */
CDocumentControllerBase.prototype.CanMergeTableCells = function(){return false;};
/**
 * Check whether we can split table cells.
 * @returns {boolean}
 */
CDocumentControllerBase.prototype.CanSplitTableCells = function(){return false;};
/**
 * Distribute table cells by width or height.
 * @returns {boolean}
 */
CDocumentControllerBase.prototype.DistributeTableCells = function(isHorizontally)
{
	return false;
};
/**
 * Update the interface state.
 */
CDocumentControllerBase.prototype.UpdateInterfaceState = function(){};
/**
 * Update the rulers state.
 */
CDocumentControllerBase.prototype.UpdateRulersState = function(){};
/**
 * Update the selection and cursor state.
 */
CDocumentControllerBase.prototype.UpdateSelectionState = function(){};
/**
 * Get the current selection and cursor state.
 */
CDocumentControllerBase.prototype.GetSelectionState = function(){return [];};
/**
 * Set the current selection and cursor state.
 * @param State
 * @param StateIndex
 */
CDocumentControllerBase.prototype.SetSelectionState = function(State, StateIndex){};
/**
 * Add a hyperlink.
 * @param Props
 */
CDocumentControllerBase.prototype.AddHyperlink = function(Props){return null;};
/**
 * Change a hyperlink.
 * @param Props
 */
CDocumentControllerBase.prototype.ModifyHyperlink = function(Props){};
/**
 * Delete a hyperlink.
 */
CDocumentControllerBase.prototype.RemoveHyperlink = function(){};
/**
 * Check whether a hyperlink can be added.
 * @returns {boolean}
 */
CDocumentControllerBase.prototype.CanAddHyperlink = function(bCheckInHyperlink){return false;};
/**
 * Check whether the cursor is currently in a hyperlink.
 * @returns {?ParaHyperlink}
 */
CDocumentControllerBase.prototype.IsCursorInHyperlink = function(bCheckEnd){return null;};
/**
 * Add a comment.
 * @param Comment
 */
CDocumentControllerBase.prototype.AddComment = function(Comment){};
/**
 * Check whether a comment can be added.
 * @returns {boolean}
 */
CDocumentControllerBase.prototype.CanAddComment = function(){return false;};
/**
 * Get the physical position on the page for the anchor by the selection.
 * @returns {{X0: number, X1: number, Y: number, Page: number}}
 */
CDocumentControllerBase.prototype.GetSelectionAnchorPos = function(){return {X0 : 0, X1 : 0, Y : 0, Page : 0};};
/**
 * Start the selection from the current position.
 */
CDocumentControllerBase.prototype.StartSelectionFromCurPos = function(){};
/**
 * Save the document state of the changes before accepting other users' changes.
 * @param State
 */
CDocumentControllerBase.prototype.SaveDocumentStateBeforeLoadChanges = function(State){};
/**
 * Restore the document state after loading changes.
 * @param State
 */
CDocumentControllerBase.prototype.RestoreDocumentStateAfterLoadChanges = function(State){};
/**
 * Get the sizes of the current column.
 * @returns {{W: number, H: number}}
 */
CDocumentControllerBase.prototype.GetColumnSize = function(){return {W : 0, H : 0};};
/**
 * Get the settings of the current section
 * @returns {?AscWord.SectPr}
 */
CDocumentControllerBase.prototype.GetCurrentSectionPr = function(){return null;};
/**
 * The difference from RemoveSelection is that we reset the selection from text but do not reset it from autoshapes
 */
CDocumentControllerBase.prototype.RemoveTextSelection = function(){};
/**
 * Add a CBlockLevelSdt class at the current cursor position.
 */
CDocumentControllerBase.prototype.AddContentControl = function(nContentControlType){return null;};
/**
 * Get the style by the selected fragment
 */
CDocumentControllerBase.prototype.GetStyleFromFormatting = function(){return null;};
/**
 * Up to the given paragraph, look for the last similar numbering
 * @param oContinueEngine {CDocumentNumberingContinueEngine}
 */
CDocumentControllerBase.prototype.GetSimilarNumbering = function(oContinueEngine){};
/**
 * Check whether any placeholder is currently selected, and if so, return the managing object
 * @returns {?Object}
 */
CDocumentControllerBase.prototype.GetPlaceHolderObject = function(){return null;};
/**
 * Get an array of all fields in the document (simple and complex)
 * @param isUseSelection {boolean} search by the selection or absolutely all
 * @param arrFields - the array that we fill; if not set, a new one is created and returned
 * @returns {Array}
 */
CDocumentControllerBase.prototype.GetAllFields = function(isUseSelection, arrFields){return arrFields ? arrFields : [];};
/**
 * Check whether table cells are currently being selected
 * @returns {boolean}
 */
CDocumentControllerBase.prototype.IsTableCellSelection = function(){return false;};
CDocumentControllerBase.prototype.IsSelectionLocked  = function(CheckType)
{
};
/**
 * Look for the next field in the given direction
 * @param isNext {boolean}
 * @param isCurrent {boolean}
 * @return {?CInlineLevelSdt}
 */
CDocumentControllerBase.prototype.FindNextFillingForm = function(isNext, isCurrent) {return null;};
/**
 * Fill the array of the current changes in review (track changes)
 * @param oTrackManager {AscWord.CTrackRevisionsManager}
 */
CDocumentControllerBase.prototype.CollectSelectedReviewChanges = function(oTrackManager) {};
/**
 * Get the top current class (for autoshapes, if we are not standing in a shape, the outer content is returned, and not the
 * inner one for the selected shape)
 * @returns {?CDocumentContent}
 */
CDocumentControllerBase.prototype.GetCurrentTopDocContent = function(){return null;};
/**
 * Returns the top-level contents the selection covers. Several footnotes or endnotes can be selected at once.
 * @returns {CDocumentContent[]}
 */
CDocumentControllerBase.prototype.GetSelectedTopDocContents = function()
{
	let docContent = this.GetCurrentTopDocContent();
	return docContent ? [docContent] : [];
};
