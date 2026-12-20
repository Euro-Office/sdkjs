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
	 * MERGEFIELD field
	 * @constructor
	 * @extends AscWord.FieldInstructionBase
	 */
	function CFieldInstructionMERGEFIELD()
	{
		AscWord.FieldInstructionBase.call(this);
		
		this.Name       = "";
		this.TextBefore = ""; // \b
		this.TextAfter  = ""; // \f
		this.TextFormat = ""; // \* Upper, Lower, FirstCap or Caps
		this.DateFormat = ""; // \@
		this.NumberFormat = ""; // \#
	}
	CFieldInstructionMERGEFIELD.prototype = Object.create(AscWord.FieldInstructionBase.prototype);
	CFieldInstructionMERGEFIELD.prototype.constructor = CFieldInstructionMERGEFIELD;
	CFieldInstructionMERGEFIELD.prototype.Type = AscWord.fieldtype_MERGEFIELD;
	
	CFieldInstructionMERGEFIELD.prototype.SetName = function(value)
	{
		this.Name = value;
	};
	CFieldInstructionMERGEFIELD.prototype.GetName = function()
	{
		return this.Name;
	};
	CFieldInstructionMERGEFIELD.prototype.SetTextBefore = function(value)
	{
		this.TextBefore = value;
	};
	CFieldInstructionMERGEFIELD.prototype.SetTextAfter = function(value)
	{
		this.TextAfter = value;
	};
	CFieldInstructionMERGEFIELD.prototype.SetDateFormat = function(value)
	{
		this.DateFormat = value;
	};
	CFieldInstructionMERGEFIELD.prototype.SetNumberFormat = function(value)
	{
		this.NumberFormat = value;
	};
	CFieldInstructionMERGEFIELD.prototype.addGeneralSwitches = function(switches)
	{
		AscWord.FieldInstructionBase.prototype.addGeneralSwitches.call(this, switches);

		for (let i = 0; i < (switches ? switches.length : 0); ++i)
		{
			let format = TEXT_FORMATS[switches[i].toUpperCase()];
			if (format)
				this.TextFormat = format;
		}
	};
	/**
	 * The text that replaces the field in a merged letter: the value with its date or number format and its case
	 * switch applied, and the texts of the \b and \f switches around it if it is not empty
	 * @param {string} value
	 * @param {number} [lcid] the language of the field, for the names and separators of dates and numbers
	 * @returns {string}
	 */
	CFieldInstructionMERGEFIELD.prototype.GetMergedText = function(value, lcid)
	{
		let text = (undefined === value || null === value) ? "" : "" + value;
		if (!text)
			return "";

		text = this.private_ApplyDateOrNumberFormat(text, lcid, "number" === typeof value ? value : undefined);
		return this.TextBefore + applyTextFormat(text, this.TextFormat) + this.TextAfter;
	};
	/**
	 * Formats a value that is read as a date with \@, or as a number with \#. Other values stay as they are.
	 * The value is read in the editor's language, as the data source is converted with it, and formatted in the
	 * field's language.
	 * @param {string} text
	 * @param {number} [lcid] the field's language
	 * @param {number} [number] the value, when the data source gave a number and not a text
	 * @returns {string}
	 */
	CFieldInstructionMERGEFIELD.prototype.private_ApplyDateOrNumberFormat = function(text, lcid, number)
	{
		if (!this.DateFormat && !this.NumberFormat)
			return text;

		let cultureInfo = (undefined !== lcid && AscCommon.g_aCultureInfos[lcid]) || AscCommon.g_oDefaultCultureInfo;
		let parsed = AscCommon.g_oFormatParser.parse(text, AscCommon.g_oDefaultCultureInfo);

		let format = null;
		if (undefined === number)
			number = parseNumber(text, parsed);

		if (this.DateFormat && parsed && parsed.bDateTime)
		{
			format = AscCommon.oNumFormatCache.get(this.DateFormat, AscCommon.NumFormatType.WordFieldDate);
			number = parsed.value;
		}
		else if (this.NumberFormat && null !== number)
		{
			format = AscCommon.oNumFormatCache.get(this.NumberFormat, AscCommon.NumFormatType.WordFieldNumeric);
		}

		return format ? format.formatToWord(number, 15, cultureInfo) : text;
	};
	CFieldInstructionMERGEFIELD.prototype.ToString = function()
	{
		let result = " MERGEFIELD ";
		if (this.Name)
			result += quote(this.Name) + " ";

		if (this.TextBefore)
			result += "\\b " + quote(this.TextBefore) + " ";

		if (this.TextAfter)
			result += "\\f " + quote(this.TextAfter) + " ";

		if (this.DateFormat)
			result += "\\@ " + quote(this.DateFormat) + " ";

		if (this.NumberFormat)
			result += "\\# " + quote(this.NumberFormat) + " ";

		if (this.TextFormat)
			result += "\\* " + this.TextFormat + " ";

		if (this.isMergeFormat())
			result += "\\* MERGEFORMAT ";
		
		return result;
	};

	const TEXT_FORMATS = {
		"UPPER"    : "Upper",
		"LOWER"    : "Lower",
		"FIRSTCAP" : "FirstCap",
		"CAPS"     : "Caps"
	};

	function applyTextFormat(text, format)
	{
		switch (format)
		{
			case "Upper": return text.toUpperCase();
			case "Lower": return text.toLowerCase();
			case "FirstCap": return text.charAt(0).toUpperCase() + text.slice(1);
			case "Caps": return text.replace(/(^|\s)(\S)/g, function(match, space, letter) { return space + letter.toUpperCase(); });
		}
		return text;
	}

	/**
	 * A value read as a number. Recipients converted on the server, from xlsx or CSV, have numbers with a point as
	 * the decimal separator and no group separators, so that form comes first: "1.234" is 1.234, also in Danish.
	 * Other text is read in the editor's language, so Danish "1.234,5" is 1234.5.
	 * @param {string} text
	 * @param {?Object} parsed the value parsed in the editor's language
	 * @returns {?number}
	 */
	function parseNumber(text, parsed)
	{
		if (/^\s*[-+]?\d+(\.\d+)?\s*$/.test(text))
			return parseFloat(text);

		return parsed && !parsed.bDateTime && "number" === typeof parsed.value ? parsed.value : null;
	}

	/**
	 * An argument or switch text for a field instruction, as the parser reads it back. It is quoted only when it has
	 * to be: when it is empty, holds a space, a tab or a quotation mark, or starts with a backslash. The parser reads \"
	 * in quotes as a quotation mark and keeps every other backslash, so a quoted text cannot end with a backslash.
	 */
	function quote(text)
	{
		if (text && !/[ \t"]/.test(text) && '\\' !== text.charAt(0))
			return text;

		// The parser reads \" in quotes as a quotation mark and keeps every other backslash
		return "\"" + text.replace(/"/g, "\\\"") + "\"";
	}
	/**
	 * A mail merge field other than MERGEFIELD: IF, NEXT, NEXTIF, SKIPIF, MERGEREC, MERGESEQ or FILLIN. These are not
	 * evaluated yet. Read as their own type they are not taken for cross-references, and updating them keeps their
	 * result.
	 * @constructor
	 * @extends AscWord.FieldInstructionBase
	 * @param {number} type
	 */
	function CFieldInstructionOtherMailMergeField(type)
	{
		AscWord.FieldInstructionBase.call(this);

		this.Type = type;
	}
	CFieldInstructionOtherMailMergeField.prototype = Object.create(AscWord.FieldInstructionBase.prototype);
	CFieldInstructionOtherMailMergeField.prototype.constructor = CFieldInstructionOtherMailMergeField;
	CFieldInstructionOtherMailMergeField.prototype.ToString = function()
	{
		return this.InstructionLine;
	};
	//--------------------------------------------------------export----------------------------------------------------
	window['AscWord'].CFieldInstructionMERGEFIELD = CFieldInstructionMERGEFIELD;
	window['AscWord'].CFieldInstructionOtherMailMergeField = CFieldInstructionOtherMailMergeField;
	window['AscWord'].quoteFieldArgument = quote;
	
})(window);
