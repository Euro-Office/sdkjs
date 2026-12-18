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

(function(window, undefined)
{
	const DOCUMENT_SPELLING_MAX_PARAGRAPHS = 50;   // maximum number of paragraphs that we check in the timer
	const DOCUMENT_SPELLING_MAX_ERRORS     = 2000; // maximum number of errors that are drawn

	const DOCUMENT_SPELLING_EXCEPTIONAL_WORDS = {
		"Teamlab" : true, "teamlab" : true, "OnlyOffice" : true, "ONLYOFFICE" : true, "API" : true
	};


	/**
	 * Spell checking in the document. Here the paragraphs that need to be checked will be stored. Paragraphs in
	 * which there are already misspelled words, as well as a set of words that are ignored during the check
	 * @constructor
	 */
	function CDocumentSpellChecker()
	{
		this.Use          = true;
		this.Active       = 1;
		this.ErrorsExceed = false;
		this.ErrorsLimit  = true;  // Stop the check after DOCUMENT_SPELLING_MAX_ERRORS errors
		this.PassTotal    = 0;     // Paragraphs in the current check pass, for the progress
		this.Progress     = null;  // The progress last sent to the interface
		this.Paragraphs  = {}; // Paragraphs that have spelling errors (an object keyed by the paragraph Id)
		this.Words       = {}; // Words that the user decided to skip (clicked "ignore all") during spell checking
		this.CheckPara   = {}; // Paragraphs in which spell checking needs to be started
		this.CurPara     = {}; // Paragraphs in which we did not check some words because the cursor was in them
		this.Settings    = new AscCommon.CSpellCheckSettings();

		this.WaitingParagraphs = {}; // Paragraphs waiting for a response from the server

		// Fill the initial list of exceptions
		this.Words = DOCUMENT_SPELLING_EXCEPTIONAL_WORDS;
	}

	CDocumentSpellChecker.prototype.TurnOff = function()
	{
		this.Active -= 1;
	};
	CDocumentSpellChecker.prototype.TurnOn = function()
	{
		this.Active += 1;
	};
	CDocumentSpellChecker.prototype.SetSettings = function(oSettings)
	{
		if (!this.Settings.IsEqual(oSettings))
		{
			this.Settings = oSettings.Copy();
			return true;
		}

		return false;
	};
	CDocumentSpellChecker.prototype.GetSettings = function()
	{
		return this.Settings;
	};
	CDocumentSpellChecker.prototype.IsOn = function()
	{
		return (1 === this.Active);
	};
	CDocumentSpellChecker.prototype.IsErrorsExceed = function()
	{
		return this.ErrorsExceed;
	};
	/**
	 * Turns the limit of DOCUMENT_SPELLING_MAX_ERRORS errors on or off. Without the limit the whole document is
	 * checked, which the spellcheck panel needs to step through all the errors.
	 * @param {boolean} isLimit
	 */
	CDocumentSpellChecker.prototype.SetErrorsLimit = function(isLimit)
	{
		this.ErrorsLimit = isLimit;
		if (!isLimit)
			this.ErrorsExceed = false;
	};
	CDocumentSpellChecker.prototype.AddParagraphWithErrors = function(oParagraph)
	{
		this.Paragraphs[oParagraph.GetId()] = oParagraph;
	};
	CDocumentSpellChecker.prototype.RemoveParagraphWithErrors = function(oParagraph)
	{
		delete this.Paragraphs[oParagraph.GetId()];
	};
	CDocumentSpellChecker.prototype.Reset = function()
	{
		this.Paragraphs = {};
		this.CheckPara  = {};
		this.CurPara    = {};

		this.WaitingParagraphs = {};

		this.ErrorsExceed = false;
	};
	CDocumentSpellChecker.prototype.IsIgnored = function(sWord)
	{
		return (undefined !== this.Words[sWord]);
	};
	CDocumentSpellChecker.prototype.AddToIgnore = function(sWord)
	{
		this.Words[sWord] = true;

		for (let sId in this.Paragraphs)
		{
			this.Paragraphs[sId].SpellChecker.Ignore(sWord);
		}
	};
	CDocumentSpellChecker.prototype.AddParagraphToCheck = function(oParagraph)
	{
		this.CheckPara[oParagraph.GetId()] = oParagraph;
	};
	CDocumentSpellChecker.prototype.GetErrorsCount = function()
	{
		let nCount = 0;
		for (let sId in this.Paragraphs)
		{
			let oParagraph = this.Paragraphs[sId];
			nCount += oParagraph.GetSpellChecker().GetErrorsCount();
		}
		return nCount;
	};
	CDocumentSpellChecker.prototype.ContinueSpellCheck = function()
	{
		if (!this.IsOn() || this.IsErrorsExceed())
			return;

		// Until the previous paragraphs are processed, we do not start new ones
		if (!this.private_HaveWaitingParagraphs())
		{
			// This function runs in a timer, so we do not check all paragraphs at once here, to avoid
			// big slowdowns, but run several at a time.

			let nCounter = 0;
			for (let sId in this.CheckPara)
			{
				let oParagraph = this.CheckPara[sId];

				if (oParagraph.IsUseInDocument() && !oParagraph.ContinueSpellCheck(false))
					break;

				delete this.CheckPara[sId];
				nCounter++;

				if (nCounter > DOCUMENT_SPELLING_MAX_PARAGRAPHS)
					break;
			}

			this.private_CheckErrorsExceed();
		}


		for (let sId in this.CurPara)
		{
			let oParagraph = this.CurPara[sId];
			delete this.CurPara[sId];
			oParagraph.SpellChecker.ResetElementsWithCurrentState();
			oParagraph.SpellChecker.Check();
		}

		this.private_SendProgress();
	};
	/**
	 * The paragraphs that are not checked yet: queued for a check, waiting for the answer of the spellchecker,
	 * or with a word at the cursor left for later
	 * @returns {number}
	 */
	CDocumentSpellChecker.prototype.GetPendingParagraphsCount = function()
	{
		let ids   = {};
		let count = 0;
		[this.CheckPara, this.WaitingParagraphs, this.CurPara].forEach(function(paragraphs)
		{
			for (let id in paragraphs)
			{
				if (!ids[id])
				{
					ids[id] = true;
					++count;
				}
			}
		});
		return count;
	};
	/**
	 * The progress of the current check pass. Total is the largest number of pending paragraphs since the last
	 * complete check, so the document is not walked to count its paragraphs.
	 * @returns {{Checked: number, Total: number, IsComplete: boolean, IsStopped: boolean}}
	 */
	CDocumentSpellChecker.prototype.GetProgress = function()
	{
		let pending = this.GetPendingParagraphsCount();
		if (!pending)
			this.PassTotal = 0;
		else if (pending > this.PassTotal)
			this.PassTotal = pending;

		return {
			Checked    : this.PassTotal - pending,
			Total      : this.PassTotal,
			IsComplete : 0 === pending,
			IsStopped  : !this.Use || !this.IsOn()
		};
	};
	/**
	 * Sends asc_onSpellCheckProgress(checked, total, isComplete, isStopped) when the progress has changed
	 */
	CDocumentSpellChecker.prototype.private_SendProgress = function()
	{
		let progress = this.GetProgress();
		let last     = this.Progress;
		if (last
			&& last.Checked === progress.Checked
			&& last.Total === progress.Total
			&& last.IsComplete === progress.IsComplete
			&& last.IsStopped === progress.IsStopped)
			return;

		this.Progress = progress;

		let api = Asc.editor || window.editor;
		if (api && api.sendEvent)
			api.sendEvent("asc_onSpellCheckProgress", progress.Checked, progress.Total, progress.IsComplete, progress.IsStopped);
	};
	CDocumentSpellChecker.prototype.private_HaveWaitingParagraphs = function()
	{
		for (let sId in this.WaitingParagraphs)
		{
			return true;
		}

		return false;
	};
	CDocumentSpellChecker.prototype.private_CheckErrorsExceed = function()
	{
		// TODO: Send a message
		if (this.ErrorsLimit && this.GetErrorsCount() > DOCUMENT_SPELLING_MAX_ERRORS)
			this.ErrorsExceed = true;
	};
	CDocumentSpellChecker.prototype.AddCurrentParagraph = function(oParagraph)
	{
		this.CurPara[oParagraph.GetId()] = oParagraph;
	};
	CDocumentSpellChecker.prototype.CheckCurrentParagraph = function()
	{
		for (let sId in this.CheckPara)
		{
			let oParagraph = this.CheckPara[sId];
			oParagraph.ContinueSpellCheck(true);
			delete this.CheckPara[sId];
		}

		for (let sId in this.CurPara)
		{
			let oParagraph = this.CurPara[sId];
			delete this.CurPara[sId];
			oParagraph.SpellChecker.ResetElementsWithCurrentState();
			oParagraph.SpellChecker.Check(undefined, true);
		}
	};
	/**
	 * Checks the paragraph at once, also the word at the cursor. The background check leaves the word at the cursor
	 * for later because it may still be typed, and keeps the paragraph pending until the cursor leaves the word.
	 * The spellcheck panel needs this when it finds no more words: the word it has just changed has the cursor, so
	 * otherwise the check never completes.
	 * @param {AscWord.Paragraph} paragraph
	 */
	CDocumentSpellChecker.prototype.CheckCurrentWord = function(paragraph)
	{
		if (!this.IsOn() || !paragraph)
			return;

		let id = paragraph.GetId();
		if (this.CheckPara[id])
		{
			delete this.CheckPara[id];
			paragraph.ContinueSpellCheck(true);
		}

		if (this.CurPara[id])
		{
			delete this.CurPara[id];
			paragraph.SpellChecker.ResetElementsWithCurrentState();
			paragraph.SpellChecker.Check(undefined, true);
		}
	};
	CDocumentSpellChecker.prototype.AddWaitingParagraph = function(oParagraph, RecalcId, Words, Langs)
	{
		let sParaId = oParagraph.GetId();
		let oInfo   = this.WaitingParagraphs[sParaId];
		if (!oInfo || !oInfo.IsEqual(Words, Langs, RecalcId))
		{
			this.WaitingParagraphs[sParaId] = new CWaitingInfo(Words, Langs, RecalcId);
			return true;
		}

		return false;
	};
	CDocumentSpellChecker.prototype.IsWaitingParagraph = function(oParagraph)
	{
		return (undefined !== this.WaitingParagraphs[oParagraph.GetId()]);
	};
	CDocumentSpellChecker.prototype.RemoveWaitingParagraph = function(oParagraph)
	{
		let sParaId = oParagraph.GetId();
		if (this.WaitingParagraphs[sParaId])
			delete this.WaitingParagraphs[sParaId];
	};
	CDocumentSpellChecker.prototype.RemoveWaitingParagraphById = function(sParaId)
	{
		if (this.WaitingParagraphs[sParaId])
			delete this.WaitingParagraphs[sParaId]
	};

	/**
	 * A class containing information
	 * @constructor
	 */
	function CWaitingInfo(arrWords, arrLangs, nRecalcId)
	{
		this.Words    = arrWords;
		this.Langs    = arrLangs;
		this.RecalcId = nRecalcId;
	}
	CWaitingInfo.prototype.IsEqual = function(arrWords, arrLangs, nRecalcId)
	{
		let nLen = this.Words.length;
		if (this.RecalcId !== nRecalcId
			|| undefined === arrWords
			|| undefined === arrLangs
			|| nLen !== arrWords.length
			|| nLen !== arrLangs.length)
			return false;

		for (let nIndex = 0; nIndex < nLen; nIndex++)
		{
			if (this.Words[nIndex] !== arrWords[nIndex] || this.Langs[nIndex] !== arrLangs[nIndex])
				return false;
		}

		return true;
	};

	//--------------------------------------------------------export----------------------------------------------------
	AscWord.CDocumentSpellChecker = CDocumentSpellChecker;

})(window);

