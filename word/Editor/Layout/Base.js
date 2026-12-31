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
	const DEFAULT_PAGE_WIDTH  = 210;
	const DEFAULT_PAGE_HEIGHT = 297;
	
	/**
	 * Base class for the document view
	 * @param oLogicDocument {CDocument}
	 * @constructor
	 */
	function CDocumentLayoutBase(oLogicDocument)
	{
		this.LogicDocument = oLogicDocument;
		this.SectionsInfo  = oLogicDocument.GetSections();
	}
	
	CDocumentLayoutBase.prototype.IsPrintMode = function()
	{
		return false;
	};
	CDocumentLayoutBase.prototype.IsReadMode = function()
	{
		return false;
	};
	/**
	 * Draw the headings
	 * @returns {boolean}
	 */
	CDocumentLayoutBase.prototype.IsHeaders = function()
	{
		return true;
	};
	/**
	 * Additional font coefficient
	 * returns {number}
	 */
	CDocumentLayoutBase.prototype.GetFontScale = function()
	{
		return 1;
	};
	/**
	 * Get the headers/footers and the section on the given page
	 * @param nPageAbs
	 * @param isFirst
	 * @param isEven
	 * @returns {{Header : null, SectPr : AscWord.SectPr, Footer : null}}
	 */
	CDocumentLayoutBase.prototype.GetSectionHdrFtr = function(nPageAbs, isFirst, isEven)
	{
		let oLogicDocument = this.LogicDocument;
		
		let docPage      = oLogicDocument.GetPage(nPageAbs);
		let sectionIndex = docPage.GetSection(0).GetIndex();
		let sectPr       = this.SectionsInfo.GetSectPrByIndex(sectionIndex);
		let startSectPr  = sectPr;
		
		isEven  = isEven && sectPr.IsEvenAndOdd();
		isFirst = isFirst && sectPr.IsTitlePage();
		
		let oHeader = null;
		let oFooter = null;
		while (sectionIndex >= 0)
		{
			sectPr = this.SectionsInfo.GetSectPrByIndex(sectionIndex--);
			
			if (!oHeader)
				oHeader = sectPr.GetHdrFtr(true, isFirst, isEven);
			
			if (!oFooter)
				oFooter = sectPr.GetHdrFtr(false, isFirst, isEven);
			
			if (oHeader && oFooter)
				break;
		}
		
		return {
			Header : oHeader,
			Footer : oFooter,
			SectPr : startSectPr
		};
	};
	/**
	 * Get the bounds within which the content of the main part of the document must be calculated
	 * @param nPageAbs {number}
	 * @param oSectPr {AscWord.SectPr}
	 * @returns {{X : number, Y : number, XLimit : number, YLimit : number}}
	 */
	CDocumentLayoutBase.prototype.GetPageContentFrame = function(nPageAbs, oSectPr)
	{
		return {
			X      : 0,
			Y      : 0,
			XLimit : DEFAULT_PAGE_WIDTH,
			YLimit : DEFAULT_PAGE_HEIGHT
		};
	};
	/**
	 * Get the content bounds for the given column and the given page
	 * @param nPageAbs {number}
	 * @param nColumnAbs {number}
	 * @param oSectPr {AscWord.SectPr}
	 * @returns {{ColumnSpaceBefore : number, X : number, ColumnSpaceAfter : number, Y : number, XLimit : number, YLimit : number}}
	 */
	CDocumentLayoutBase.prototype.GetColumnContentFrame = function(nPageAbs, nColumnAbs, oSectPr)
	{
		return {
			X                 : 0,
			Y                 : 0,
			XLimit            : DEFAULT_PAGE_WIDTH,
			YLimit            : DEFAULT_PAGE_HEIGHT,
			ColumnSpaceBefore : 0,
			ColumnSpaceAfter  : 0
		};
	};
	/**
	 * Get the section settings on the given page
	 * @param pageAbs {number}
	 * @returns {AscWord.SectPr}
	 */
	CDocumentLayoutBase.prototype.GetPageStartSection = function(pageAbs)
	{
		let docPage = this.LogicDocument.GetPage(pageAbs);
		let pageSection = docPage ? docPage.GetSection(0) : null;
		let sectPr = pageSection ? pageSection.GetSectPr() : this.LogicDocument.GetFinalSectPr();
		return this.CheckSectPr(sectPr);
	};
	CDocumentLayoutBase.prototype.GetSectionByElement = function(element)
	{
		return this.SectionsInfo.GetSectPrByElement(element);
	};
	CDocumentLayoutBase.prototype.CheckSectPr = function(sectPr)
	{
		return sectPr;
	};
	CDocumentLayoutBase.prototype.GetFinalSectPr = function()
	{
		return this.LogicDocument.SectPr;
	};
	/**
	 * Get the section number in the overall list of sections
	 * @param oSectPr {AscWord.SectPr}
	 * @returns {number}
	 */
	CDocumentLayoutBase.prototype.GetSectionIndex = function(oSectPr)
	{
		return this.SectionsInfo.Find(oSectPr);
	};
	/**
	 * Get the time (in milliseconds) available for a single synchronous recalculation of pages
	 * @returns {number}
	 */
	CDocumentLayoutBase.prototype.GetCalculateTimeLimit = function()
	{
		return 10;
	};
	/**
	 * Get the change coefficient of the given section
	 * @param oSectPr
	 * @returns {number}
	 */
	CDocumentLayoutBase.prototype.GetScaleBySection = function(oSectPr)
	{
		return 1;
	};
	/**
	 * @returns {number}
	 */
	CDocumentLayoutBase.prototype.calculateIndent = function(ind, sectPr)
	{
		return ind;
	};
	//--------------------------------------------------------export----------------------------------------------------
	AscWord.CDocumentLayoutBase = CDocumentLayoutBase;
	AscWord.DEFAULT_PAGE_HEIGHT = DEFAULT_PAGE_HEIGHT;
	AscWord.DEFAULT_PAGE_WIDTH  = DEFAULT_PAGE_WIDTH;

})(window);
