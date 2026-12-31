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


(function()
{
	/**
	 * @constructor
	 */
	function DocumentPageSection()
	{
		this.Pos    = 0;
		this.EndPos = -1;
		
		this.ResetSectionStart = false; // If the section was split inside a block-level content control
		
		this.Y      = 0;
		this.YLimit = 0;
		
		this.YLimit2 = 0;
		
		this.Index   = -1;
		this.SectPr  = null;
		
		this.Columns = [];
		this.ColumnsSep = false;
		
		this.IterationsCount       = 0;
		this.CurrentY              = 0;
		this.RecalculateBottomLine = true;
		this.CanDecrease           = true;
		this.WasIncrease           = false; // Whether there was an increase at least once
		this.IterationStep         = 10;
		this.IterationDirection    = 0;
	}
	/**
	 * Initialize the parameters of this section
	 * @param {number} nPageAbs
	 * @param {AscWord.SectPr} oSectPr
	 * @param {Number} nSectionIndex
	 */
	DocumentPageSection.prototype.Init = function(nPageAbs, oSectPr, nSectionIndex)
	{
		var oFrame  = oSectPr.GetContentFrame(nPageAbs);
		var nX      = oFrame.Left;
		var nXLimit = oFrame.Right;
		
		for (var nCurColumn = 0, nColumnsCount = oSectPr.GetColumnCount(); nCurColumn < nColumnsCount; ++nCurColumn)
		{
			this.Columns[nCurColumn] = new AscWord.DocumentPageColumn();
			
			this.Columns[nCurColumn].X      = nX;
			this.Columns[nCurColumn].XLimit = nColumnsCount - 1 === nCurColumn ? nXLimit : nX + oSectPr.GetColumnWidth(nCurColumn);
			
			nX += oSectPr.GetColumnWidth(nCurColumn) + oSectPr.GetColumnSpace(nCurColumn);
		}
		this.ColumnsSep = oSectPr.GetColumnSep();
		
		this.Y       = oFrame.Top;
		this.YLimit  = oFrame.Bottom;
		this.YLimit2 = oFrame.Bottom;
		this.Index   = nSectionIndex;
		this.SectPr  = oSectPr;
		
		this.ResetBottomLimitCalculation();
	};
	DocumentPageSection.prototype.ResetBottomLimitCalculation = function()
	{
		this.IterationsCount       = 0;
		this.CurrentY              = 0;
		this.RecalculateBottomLine = true;
		this.CanDecrease           = true;
		this.WasIncrease           = false;
		this.IterationStep         = 10;
		this.IterationDirection    = 0;
	};
	DocumentPageSection.prototype.GetIndex = function()
	{
		return this.Index;
	};
	DocumentPageSection.prototype.GetSectPr = function()
	{
		return this.SectPr;
	};
	DocumentPageSection.prototype.Copy = function()
	{
		var NewSection = new DocumentPageSection();
		
		NewSection.Pos    = this.Pos;
		NewSection.EndPos = this.EndPos;
		NewSection.Y      = this.Y;
		NewSection.YLimit = this.YLimit;
		
		for (var ColumnIndex = 0, Count = this.Columns.length; ColumnIndex < Count; ++ColumnIndex)
		{
			NewSection.Columns[ColumnIndex] = this.Columns[ColumnIndex].Copy();
		}
		
		return NewSection;
	};
	DocumentPageSection.prototype.Shift = function(Dx, Dy)
	{
		this.Y      += Dy;
		this.YLimit += Dy;
		
		for (var ColumnIndex = 0, Count = this.Columns.length; ColumnIndex < Count; ++ColumnIndex)
		{
			this.Columns[ColumnIndex].Shift(Dx, Dy);
		}
	};
	DocumentPageSection.prototype.CorrectY = function(y)
	{
		return (y < this.Y ? this.Y : (y > this.YLimit ? this.YLimit : y));
	};
	/**
	 * Whether the process of calculating the bottom boundary of the section break on the current page is underway
	 * @returns {boolean}
	 */
	DocumentPageSection.prototype.IsCalculatingSectionBottomLine = function()
	{
		return (this.IterationsCount > 0 && true === this.RecalculateBottomLine);
	};
	/**
	 * Whether the bottom boundary of the section break on the current page can be calculated
	 * @returns {boolean}
	 */
	DocumentPageSection.prototype.CanRecalculateBottomLine = function()
	{
		return this.RecalculateBottomLine;
	};
	/**
	 * Forbid the possibility of calculating the bottom boundary of the section break on the current page
	 */
	DocumentPageSection.prototype.ForbidRecalculateBottomLine = function()
	{
		this.RecalculateBottomLine = false;
	};
	DocumentPageSection.prototype.GetY = function()
	{
		return this.Y;
	};
	DocumentPageSection.prototype.GetYLimit = function()
	{
		if (0 === this.IterationsCount)
			return this.YLimit;
		else
			return this.CurrentY;
	};
	/**
	 * Perform a step of calculating the bottom boundary of the section break
	 * @param {boolean} isIncrease
	 * @returns {number}
	 */
	DocumentPageSection.prototype.IterateBottomLineCalculation = function(isIncrease)
	{
		// The algorithm is as follows:
		// At the first step we predict the position of the boundary from the volume of text already present and
		// the width of the columns.
		// Then we shift the boundary by the IterationStep value, up or down depending
		// on the result of the page calculation. When the shift direction changes, we always halve the step.
		// We may also halve the step if we shift the boundary up and have shifted it down at least once
		// before. We stop the iteration on an attempt to move the boundary up
		// when the iteration step becomes less than 2 mm.
		
		if (0 === this.IterationsCount)
		{
			// We try to predict in advance the position where the split should be. Given that the columns may be of different
			// width, we calculate the total area occupied by the text. We divide it among the columns, taking into account their total
			// width.
			
			var nSumArea = 0, nSumWidth = 0;
			for (var nColumnIndex = 0, nColumnsCount = this.Columns.length; nColumnIndex < nColumnsCount; ++nColumnIndex)
			{
				var oColumn = this.Columns[nColumnIndex];
				if (true !== oColumn.Empty)
					nSumArea += (oColumn.Bounds.Bottom - this.Y) * (oColumn.XLimit - oColumn.X);
				
				nSumWidth += oColumn.XLimit - oColumn.X;
			}
			
			if (nSumWidth > 0.001)
				this.CurrentY = this.Y + nSumArea / nSumWidth;
			else
				this.CurrentY = this.Y;
		}
		else
		{
			if (false === isIncrease)
			{
				if (this.IterationDirection > 0 || this.WasIncrease)
					this.IterationStep /= 2;
				
				this.CurrentY -= this.IterationStep;
				this.IterationDirection = -1;
				
				if (this.CurrentY < this.Y)
				{
					// This can happen when we have only one row at the start of the page, which we always place
					this.CurrentY    = this.Y;
					this.CanDecrease = false;
				}
			}
			else
			{
				if (this.IterationDirection < 0)
					this.IterationStep /= 2;
				
				this.CurrentY += this.IterationStep;
				this.IterationDirection = 1;
				
				this.WasIncrease = true;
			}
		}
		
		if (this.IterationStep < 2)
			this.CanDecrease = false;
		
		this.CurrentY = Math.min(this.CurrentY, this.YLimit2);
		
		// // Recalculation LOG
		// console.log(`Calculate continuous section count=${this.IterationsCount} step=${this.IterationStep} Y=${this.CurrentY}`);
		
		this.IterationsCount++;
		return this.CurrentY;
	};
	DocumentPageSection.prototype.Reset_Columns = function()
	{
		for (var ColumnIndex = 0, Count = this.Columns.length; ColumnIndex < Count; ++ColumnIndex)
		{
			this.Columns[ColumnIndex].Reset();
		}
	};
	/**
	 * Can we perform one more iteration with reduction of the bottom boundary
	 * @returns {boolean}
	 */
	DocumentPageSection.prototype.CanDecreaseBottomLine = function()
	{
		return this.CanDecrease;
	};
	DocumentPageSection.prototype.CanIncreaseBottomLine = function()
	{
		// This function must not return false; if it does, the algorithm for calculating
		// the bottom boundary of the continuous section is working incorrectly
		// if (!(this.YLimit2 - this.CurrentY > 0.001))
		// 	console.log("Bad continuous section calculate");
		
		return (this.YLimit2 - this.CurrentY > 0.001);
	};
	DocumentPageSection.prototype.GetBottomLimit = function()
	{
		let bottomLimit = this.Y;
		for (let column = 0, columnCount = this.Columns.length; column < columnCount; ++column)
		{
			bottomLimit = Math.max(bottomLimit, this.Columns[column].Bounds.Bottom);
		}
		return bottomLimit;
	};
	//--------------------------------------------------------export----------------------------------------------------
	AscWord.DocumentPageSection = DocumentPageSection;
	
})();
