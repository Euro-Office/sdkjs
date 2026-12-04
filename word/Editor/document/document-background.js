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
	/**
	 *
	 * @constructor
	 */
	function DocumentBackground(color, unifill, shape)
	{
		this.Color         = color ? color : null;
		this.Unifill       = unifill ? unifill : null;
		this.shape         = shape ? shape : null;
		this.firstPageOnly = false;
	}
	DocumentBackground.prototype.copy = function()
	{
		let copy = new DocumentBackground(this.Color, this.Unifill, this.shape);
		copy.firstPageOnly = this.firstPageOnly;
		return copy;
	};
	DocumentBackground.prototype.draw = function(graphics, sectPr, theme, colorMap, pageIndex)
	{
		if (this.firstPageOnly && (pageIndex || 0) > 0)
			return;
		let brush = this._getBrush(theme, colorMap);
		if (!brush || !brush.isVisible())
			return;

		let h = sectPr.GetPageHeight();
		let w = sectPr.GetPageWidth();

		graphics.StartDrawShape();

		let shapeDrawer = new AscCommon.CShapeDrawer();
		brush.check(theme, colorMap);
		shapeDrawer.fromShape2(new AscFormat.ObjectToDraw(brush, null, w, h, null, null), graphics, null);

		if (brush.isSolidFill())
		{
			let RGBA = brush.getRGBAColor();
			graphics.setEndGlobalAlphaColor(RGBA.R, RGBA.G, RGBA.B);
		}
		shapeDrawer.draw(null);

		graphics.EndDrawShape();
	};
	DocumentBackground.prototype._getBrush = function(theme, colorMap)
	{
		if (this.shape && this._isShapeBrushUsable())
		{
		    let brush = this.shape.brush;
		    if (brush.isSolidFill())
		    {
		        // Normalize to a fresh solid fill to avoid VML-specific internal state
		        // that causes CShapeDrawer to render incorrectly despite correct fillType/RGBA.
		        // Resolve the color first so getRGBAColor() returns the correct values,
		        // and use CreateSolidFillRGBA to preserve alpha.
		        brush.check(theme, colorMap);
		        let RGBA = brush.getRGBAColor();
		        return AscFormat.CreateSolidFillRGBA(RGBA.R, RGBA.G, RGBA.B, RGBA.A);
		    }
		    return brush; // gradient / blip / pattern — pass through directly
		}

		if (this.Unifill)
		    return this.Unifill;

		if (this.Color)
		    return AscFormat.CreateSolidFillRGB(this.Color.r, this.Color.g, this.Color.b);

		if (this.shape)
		    return this.shape.brush; // last resort: unusable shape brush, no Color/Unifill to fall back to

		return null;
	};
	DocumentBackground.prototype._isShapeBrushUsable = function()
	{
		let brush = this.shape && this.shape.brush;
		if (!brush)
		    return false;
		return !brush.isBrokenSolidFill();
	};
	DocumentBackground.prototype.writeToBinary = function(writer)
	{
		let startPos = writer.GetCurPosition();
		writer.Skip(4);
		
		let flags = 0;
		if (this.Color)
		{
			flags |= 1;
			this.Color.Write_ToBinary(writer);
		}
		
		if (this.Unifill)
		{
			flags |= 2;
			this.Unifill.Write_ToBinary(writer);
		}
		
		if (this.shape)
		{
			flags |= 4;
			writer.WriteString2(this.shape.GetId());
		}

		if (this.firstPageOnly)
			flags |= 8;

		let endPos = writer.GetCurPosition();
		writer.Seek(startPos);
		writer.WriteLong(flags);
		writer.Seek(endPos);
	};
	DocumentBackground.prototype.readFromBinary = function(reader)
	{
		let flags = reader.GetLong();
		
		if (flags & 1)
		{
			this.Color = new CDocumentColor(0, 0, 0);
			this.Color.Read_FromBinary(reader);
		}
		
		if (flags & 2)
		{
			this.Unifill = new AscFormat.CUniFill();
			this.Unifill.Read_FromBinary(reader);
		}
		
		if (flags & 4)
		{
			let shapeId = reader.GetString2();
			this.shape = AscCommon.g_oTableId.GetById(shapeId);
		}

		this.firstPageOnly = !!(flags & 8);
	};
	DocumentBackground.prototype.getAscColor = function()
	{
		let Unifill = this.Unifill;
		if (Unifill && Unifill.fill && Unifill.fill.color)
			return AscCommon.CreateAscColor(Unifill.fill.color);
		else if (this.Color)
			return AscCommon.CreateAscColorCustom(this.Color.r, this.Color.g, this.Color.b, false);
		
		return null;
	};
	DocumentBackground.prototype.isDefault = function()
	{
		if (this.Unifill || this.shape || this.firstPageOnly)
			return false;

		return (!this.Color || this.Color.IsEqualRGB({r : 255, g : 255, b : 255}));
	};
	//--------------------------------------------------------export----------------------------------------------------
	window['AscWord']['DocumentBackground'] = DocumentBackground;
	
})(window);
