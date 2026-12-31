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

/*
 * SPDX-FileCopyrightText: Euro-Office contributors
 * Modified by Euro-Office contributors, see MODIFICATIONS.txt
 */

"use strict";

var para_Unknown                   = -1; //
var para_RunBase                   = 0x0000; // Base element, it must not be used as a standalone object
var para_Text                      = 0x0001; // Text
var para_Space                     = 0x0002; // Spaces
var para_TextPr                    = 0x0003; // Text properties
var para_End                       = 0x0004; // End of paragraph
var para_NewLine                   = 0x0010; // New line
var para_NewLineRendered           = 0x0011; // Calculated line break
var para_InlineBreak               = 0x0012; // Break inside a line (for wrapping)
var para_PageBreakRendered         = 0x0013; // Calculated page break
var para_Numbering                 = 0x0014; // An element denoting the numbering for lists
var para_Tab                       = 0x0015; // Tab
var para_Drawing                   = 0x0016; // Graphics (pictures, autoshapes, diagrams, charts)
var para_PageNum                   = 0x0017; // Page numbering
var para_FlowObjectAnchor          = 0x0018; // Anchor for "floating" objects
var para_HyperlinkStart            = 0x0019; // Start of a hyperlink
var para_HyperlinkEnd              = 0x0020; // End of a hyperlink
var para_CollaborativeChangesStart = 0x0021; // Start of changes by another editor
var para_CollaborativeChangesEnd   = 0x0022; // End of changes by another editor
var para_CommentStart              = 0x0023; // Start of a comment
var para_CommentEnd                = 0x0024; // Start of a comment
var para_PresentationNumbering     = 0x0025; // An element denoting the numbering for lists in presentations
var para_Math                      = 0x0026; // Formula
var para_Run                       = 0x0027; // Text element
var para_Sym                       = 0x0028; // Symbol
var para_Comment                   = 0x0029; // Mark of the start or end of a comment
var para_Hyperlink                 = 0x0030; // Hyperlink
var para_Math_Run                  = 0x0031; // Run in a formula
var para_Math_Placeholder          = 0x0032; // Placeholder
var para_Math_Composition          = 0x0033; // Mathematical object (fraction, superscript, etc.)
var para_Math_Text                 = 0x0034; // Text in a formula
var para_Math_Ampersand            = 0x0035; // &
var para_Field                     = 0x0036; // Field
var para_Math_BreakOperator        = 0x0037; // break operator in a formula
var para_Math_Content              = 0x0038; // math content
var para_FootnoteReference         = 0x0039; // Reference to a footnote
var para_FootnoteRef               = 0x0040; // Footnote number (must be only inside a footnote)
var para_Separator                 = 0x0041; // Separator that is used for footnotes
var para_ContinuationSeparator     = 0x0042; // Long separator that is used for footnotes
var para_PageCount                 = 0x0043; // Number of pages
var para_InlineLevelSdt            = 0x0044; // Inline container
var para_FieldChar                 = 0x0045;
var para_InstrText                 = 0x0046;
var para_Bookmark                  = 0x0047;
var para_RevisionMove              = 0x0048;
var para_EndnoteReference          = 0x0049; // Reference to a footnote
var para_EndnoteRef                = 0x004a; // Footnote number (must be only inside a footnote)
var para_PermStart                 = 0x004b;
var para_PermEnd                   = 0x004c;
var para_PdfText                   = 0x004d;
var para_PdfSpace                  = 0x004e;
var para_PTab                      = 0x004f; // Absolute position tab (history binary only, the run element type is para_Tab)

(function(window)
{
	function ReadRunElementFromBinary(oReader)
	{
		let oElement = null;
		switch (oReader.GetLong())
		{
			case para_TextPr:
			case para_Drawing:
			case para_HyperlinkStart:
			case para_InlineLevelSdt:
			case para_Bookmark:
			{
				var ElementId = oReader.GetString2();
				oElement       = g_oTableId.Get_ById(ElementId);
				return oElement;
			}
			case para_RunBase               : oElement = new AscWord.CRunElementBase(); break;
			case para_Text                  : oElement = new AscWord.CRunText(); break;
			case para_Space                 : oElement = new AscWord.CRunSpace(); break;
			case para_PdfText               : oElement = new AscWord.CPdfRunText(); break;
			case para_PdfSpace              : oElement = new AscWord.CPdfRunSpace(); break;
			case para_End                   : oElement = new AscWord.CRunParagraphMark(); break;
			case para_NewLine               : oElement = new AscWord.CRunBreak(); break;
			case para_Numbering             : oElement = new ParaNumbering(); break;
			case para_Tab                   : oElement = new AscWord.CRunTab(); break;
			case para_PTab                  : oElement = new AscWord.CRunPTab(); break;
			case para_PageNum               : oElement = new AscWord.CRunPageNum(); break;
			case para_Math_Placeholder      : oElement = new CMathText(); break;
			case para_Math_Text             : oElement = new CMathText(); break;
			case para_Math_BreakOperator    : oElement = new CMathText(); break;
			case para_Math_Ampersand        : oElement = new CMathAmp(); break;
			case para_PresentationNumbering : oElement = new ParaPresentationNumbering(); break;
			case para_FootnoteReference     : oElement = new AscWord.CRunFootnoteReference(); break;
			case para_FootnoteRef           : oElement = new AscWord.CRunFootnoteRef(); break;
			case para_Separator             : oElement = new AscWord.CRunSeparator(); break;
			case para_ContinuationSeparator : oElement = new AscWord.CRunContinuationSeparator(); break;
			case para_PageCount             : oElement = new AscWord.CRunPagesCount(); break;
			case para_FieldChar             : oElement = new ParaFieldChar(); break;
			case para_InstrText             : oElement = new ParaInstrText(); break;
			case para_RevisionMove          : oElement = new AscWord.CRunRevisionMove(); break;
			case para_EndnoteReference      : oElement = new AscWord.CRunEndnoteReference(); break;
			case para_EndnoteRef            : oElement = new AscWord.CRunEndnoteRef(); break;
		}

		if (oElement)
			oElement.Read_FromBinary(oReader);

		return oElement;
	}

	//--------------------------------------------------------export----------------------------------------------------
	window['AscWord'] = window['AscWord'] || {};
	window['AscWord'].ReadRunElementFromBinary = ReadRunElementFromBinary;

})(window);
