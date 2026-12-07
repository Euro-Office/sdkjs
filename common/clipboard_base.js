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
	///
	// api редактора должен иметь методы
	// 1) asc_IsFocus(true /* bIsNaturalFocus */) - это принимаем ли мы сейчас клавиатуру.
	// bIsNaturalFocus - это параметр, говорящий о том, что нам нужен фокус наш, исключая поля для ввода (иероглифы например)
	// 2) asc_CheckCopy(_clipboard /* CClipboardData */, _formats) - для наполнения буфера обмена.
	// В нем вызывать _clipboard.pushData(_format, _data); _formats - какие форматы нужны
	// 3) asc_PasteData(_format, ...)
	// 4) incrementCounterLongAction / decrementCounterLongAction - для залочивания вставки
	// 5) asc_SelectionCut();
	///

	// Для инициализации вызвать g_clipboardBase.Init(api); в любой момент времени

	// Import
	var AscBrowser = AscCommon.AscBrowser;

	var c_oAscClipboardDataFormat       = {
		Text        : 1,
		Html        : 2,
		Internal    : 4,
		HtmlElement : 8,
		Rtf         : 16,
		Image       : 32
	};
	var c_oClipboardPastedFrom       = {
		Word        : 0,
		Excel       : 1,
		PowerPoint  : 2
	};
	AscCommon.c_oAscClipboardDataFormat = c_oAscClipboardDataFormat;
	AscCommon.c_oClipboardPastedFrom = c_oClipboardPastedFrom;

	function CClipboardBase()
	{
		this.PasteFlag = false;
		this.CopyFlag  = false;

		this.Api = null;

		this.IsNeedDivOnCopy  = AscBrowser.isIE;
		this.IsNeedDivOnPaste = AscBrowser.isIE/* || AscBrowser.isMozilla*/;

		this.IsCopyCutOnlyInEditable = AscBrowser.isIE || AscBrowser.isMozilla;
		this.IsPasteOnlyInEditable   = AscBrowser.isIE || AscBrowser.isMozilla || AscBrowser.isSafari;

		this.CommonDivClassName = "sdk-element";

		this.CommonDivIdParent = "";

		this.CommonDivId = "asc_pasteBin";
		this.CommonDiv   = null;

		this.CommonIframeId = "asc_pasteFrame";
		this.CommonIframe   = null;

		this.ClosureParams = {};

		this.CopyPasteFocus = false;
		this.CopyPasteFocusTimer = -1;

		this.inputContext = null;
		this.LastCopyBinary = null; // для вставки по кнопке, когда браузер не позволяет

		// images counter
		this.PasteImagesCount = 0;
		this.PasteImagesCounter = 0;
		this.PasteImagesBody = "";

		this.DivOnCopyHtmlPresent = false;
		this.DivOnCopyText = "";

		this.bSaveFormat = false; //для вставки, допустим, из плагина необходимо чтобы при добавлении текста в шейп сохранялось форматирование
		this.bCut = false;
		this.forceCutSelection = null;

		this.pastedFrom = null;

		this.clearBufferTimerId = -1;

		this.needClearBuffer = false;

		this.canUseNewCopy = null;

		this._nativeClipboardBuffer = null;
	}

	CClipboardBase.prototype =
	{
		_console_log : function(_obj)
		{
			//console.log(_obj);
		},

		checkCopy : function(formats)
		{
            if (-1 != this.clearBufferTimerId)
			{
                if (formats & AscCommon.c_oAscClipboardDataFormat.Text)
				{
					this.pushData(AscCommon.c_oAscClipboardDataFormat.Text, "");
				}
				if (formats & AscCommon.c_oAscClipboardDataFormat.Html)
				{
					this.pushData(AscCommon.c_oAscClipboardDataFormat.Html, "");
				}
                if (formats & AscCommon.c_oAscClipboardDataFormat.Internal)
                {
                    this.pushData(AscCommon.c_oAscClipboardDataFormat.Internal, "");
                }

                clearTimeout(this.clearBufferTimerId);
                this.clearBufferTimerId = -1;
                return;
			}

			let res = this.Api.asc_CheckCopy(this, formats);
			this.SendCopyEvent();

			return res;
		},

		_private_oncopy : function(e)
		{
			this._console_log("oncopy");

			if (!this.isCopyEnabled()) {
				this.SendCopyDisabledEvent();
				return;
			}

			if (!this.Api.asc_IsFocus(true))
				return;

			this.ClosureParams._e = e;
			if (this.IsNeedDivOnCopy)
			{
				this.CommonDiv_Copy();
			}
			else
			{
				this.LastCopyBinary = null;
				this.checkCopy(AscCommon.c_oAscClipboardDataFormat.Text | AscCommon.c_oAscClipboardDataFormat.Html | AscCommon.c_oAscClipboardDataFormat.Internal);

				setTimeout(function(){
					//вызываю CommonDiv_End, поскольку на _private_onbeforecopy всегда делается CommonDiv_Start
					//TODO перепроверить!
					g_clipboardBase.CommonDiv_End();
				}, 0);

				e.preventDefault();
				return false;
			}
		},

		_private_oncut : function(e)
		{
			this._console_log("oncut");

			if (!this.isCopyEnabled()) {
				this.SendCopyDisabledEvent();
				return;
			}

			if (!this.Api.asc_IsFocus(true))
				return;

			this.bCut = true;

			this.ClosureParams._e = e;
			if (this.IsNeedDivOnCopy)
			{
				this.CommonDiv_Copy();
			}
			else
			{
				this.LastCopyBinary = null;
				this.checkCopy(AscCommon.c_oAscClipboardDataFormat.Text | AscCommon.c_oAscClipboardDataFormat.Html | AscCommon.c_oAscClipboardDataFormat.Internal);
			}

			this.Api.asc_SelectionCut();
			this.bCut = false;

			if (!this.IsNeedDivOnCopy)
			{
				setTimeout(function(){
					//вызываю CommonDiv_End, поскольку на _private_onbeforecopy всегда делается CommonDiv_Start
					//TODO перепроверить!
					g_clipboardBase.CommonDiv_End();
				}, 0);

				e.preventDefault();
				return false;
			}
		},

		_private_onpaste : function(e)
		{
			this._console_log("onpaste");

			if (!this.Api.asc_IsFocus(true))
				return;

			if (!this.IsNeedDivOnPaste)
				e.preventDefault();

			this.ClosureParams._e = e;
			if (this.Api.isLongAction())
				return false;

			this.PasteFlag = true;
			this.Api.incrementCounterLongAction();
			this.pastedFrom = null;

			if (this.IsNeedDivOnPaste)
			{
				window.setTimeout(function()
				{

					g_clipboardBase.Api.asc_PasteData(AscCommon.c_oAscClipboardDataFormat.HtmlElement, g_clipboardBase.CommonDiv);
					g_clipboardBase.CommonDiv_End();
					g_clipboardBase.Paste_End();

				}, 0);
				return;
			}
			else
			{
				var _clipboard = (e && e.clipboardData) ? e.clipboardData : window.clipboardData;
				if (!_clipboard || !_clipboard.getData)
					return false;

				var isDisableRawPaste = false;
				if (true === AscCommon["isDisableRawPaste"])
				{
					isDisableRawPaste = true;
					delete AscCommon["isDisableRawPaste"];
				}

				let checkImages = function (callback) {
					let items = _clipboard.items;
					if (null != items && 0 !== items.length && !isDisableRawPaste) {
						for (var i = 0; i < items.length; ++i) {
							if (items[i].kind === 'file' && items[i].type.indexOf('image/') !== -1) {
								callback(items[i]);
							}
						}
					}
				};

				var _text_format = this.ClosureParams.getData("text/plain");
				var _internal = isDisableRawPaste ? "" : this.ClosureParams.getData("text/x-custom");
				if (_internal && _internal != "" && _internal.indexOf("asc_internalData2;") == 0)
				{
					let _images = [];
					checkImages(function (_item) {
						if (_item && _item.getAsFile) {
							_images.push(_item.getAsFile());
						}
					});
					AscCommon.g_specialPasteHelper.specialPasteData.images = _images.length ? _images : null;

					this.Api.asc_PasteData(AscCommon.c_oAscClipboardDataFormat.Internal, _internal.substr("asc_internalData2;".length), null, _text_format);
					g_clipboardBase.Paste_End();
					return false;
				}


				//while commented rtf paste. reading RTF with pictures takes a very long time.
				// var _rtf_format = this.ClosureParams.getData("text/rtf");
				// if (_rtf_format)
				// {
				// 	this.Api.asc_PasteData(AscCommon.c_oAscClipboardDataFormat.Rtf, _rtf_format);
				// 	g_clipboardBase.Paste_End();
				// 	return false;
				// }

				var _html_format = isDisableRawPaste ? "" : this.ClosureParams.getData("text/html");
				if (_html_format && _html_format != "")
				{
					var nIndex = _html_format.indexOf("</html>");
					if (-1 != nIndex)
						_html_format = _html_format.substring(0, nIndex + "</html>".length);

					let _images = [];
					checkImages(function (_item) {
						if (_item && _item.getAsFile) {
							_images.push(_item.getAsFile());
						}
					});
					AscCommon.g_specialPasteHelper.specialPasteData.images = _images.length ? _images : null;

					this.CommonIframe_PasteStart(_html_format, _text_format);
					return false;
				}

				if (_text_format && _text_format != "")
				{
					let _images = [];
					checkImages(function (_item) {
						if (_item && _item.getAsFile) {
							_images.push(_item.getAsFile());
						}
					});
					AscCommon.g_specialPasteHelper.specialPasteData.images = _images.length ? _images : null;

					this.Api.asc_PasteData(AscCommon.c_oAscClipboardDataFormat.Text, _text_format);
					g_clipboardBase.Paste_End();
					return false;
				}

				var items = _clipboard.items;
                if (null != items && 0 != items.length && !isDisableRawPaste)
                {
                    g_clipboardBase.PasteImagesBody = "";
                    g_clipboardBase.PasteImagesCount = items.length;
                    g_clipboardBase.PasteImagesCounter = 0;
                    for (var i = 0; i < items.length; ++i)
                    {
                        if (items[i].kind == 'file' && items[i].type.indexOf('image/') !== -1)
                        {
                            var blob = items[i].getAsFile();
                            var reader = new FileReader();

                            reader.onload = function(e) {
                                g_clipboardBase.PasteImagesCounter++;
                                g_clipboardBase.PasteImagesBody += ("<img src=\"" + e.target.result + "\"/>");

                                if (g_clipboardBase.PasteImagesCounter == g_clipboardBase.PasteImagesCount)
                                {
                                    g_clipboardBase.CommonIframe_PasteStart("<html><body>" + g_clipboardBase.PasteImagesBody + "</body></html>");

                                    g_clipboardBase.PasteImagesBody = "";
                                    g_clipboardBase.PasteImagesCounter = 0;
                                    g_clipboardBase.PasteImagesCount = 0;
                                }
                            };

                            reader.onabort = reader.onerror = function(e) {
                                g_clipboardBase.PasteImagesCounter++;

                                if (g_clipboardBase.PasteImagesCounter == g_clipboardBase.PasteImagesCount)
                                {
                                    g_clipboardBase.CommonIframe_PasteStart("<html><body>" + g_clipboardBase.PasteImagesBody + "</body></html>");

                                    g_clipboardBase.PasteImagesBody = "";
                                    g_clipboardBase.PasteImagesCounter = 0;
                                    g_clipboardBase.PasteImagesCount = 0;
                                }
                            };

                            try
							{
                                reader.readAsDataURL(blob);
                            }
                            catch(err)
							{
                                g_clipboardBase.PasteImagesCounter++;
							}
                        }
                        else
                        {
                            g_clipboardBase.PasteImagesCounter++;
                        }
                    }

                    if (g_clipboardBase.PasteImagesCounter == g_clipboardBase.PasteImagesCount)
                        g_clipboardBase.Paste_End();

                    return false;
                }
			}

            g_clipboardBase.Paste_End();
			return false;
		},

		_private_onbeforepaste : function(e, isAttackEmulate)
		{
			this._console_log("onbeforepaste");
			
			//TODO условие добавил, чтобы не терялся фокус со строки формул при copy/paste. проверить!
			if (!this.Api.asc_IsFocus(true))
				return;
			
			//if (isAttackEmulate === true)
			{
				this.CommonDiv = this.CommonDiv_Check();
				this.CommonDiv_Start();

				this.CommonDiv.focus();
				this.StartFocus();
				this.CommonDiv_Select();
				return;
			}

			return false;
		},

		_private_onbeforecopy_select : function()
		{
			if (AscBrowser.isIE)
			{
				this._console_log("onbeforecopy_select");

				this.CommonDiv = this.CommonDiv_Check();
				this.CommonDiv_Start();
				this.CommonDiv.innerHTML = "<span> </span>";

				this.CommonDiv.focus();
				this.StartFocus();
				this.CommonDiv_Select();
			}
		},

		_private_onbeforecopy : function(e, isAttackEmulate)
		{
			this._console_log("onbeforecopy");
			
			//TODO условие добавил, чтобы не терялся фокус со строки формул при copy/paste. проверить!
			if (!this.Api.asc_IsFocus(true))
				return;
			
			//if (isAttackEmulate === true)
			{
				this.CommonDiv = this.CommonDiv_Check();
				this.CommonDiv_Start();
				this.CommonDiv.innerHTML = "<span> </span>";

				this.CommonDiv.focus();
				this.StartFocus();
				this.CommonDiv_Select();
			}

			return false;
		},

		Init : function(_api)
		{
			let t = this;
			this.Api = _api;

			window['AscCommon'].g_specialPasteHelper.Init(_api);

			this.ClosureParams.getData = function(type)
			{
				var _clipboard = (this._e && this._e.clipboardData) ? this._e.clipboardData : window.clipboardData;
				if (!_clipboard || !_clipboard.getData)
					return null;

				var _type = type;
				if (AscBrowser.isIE && (type == 'text' || type == 'text/plain'))
					_type = "Text";

				try
				{
					return _clipboard.getData(_type);
				}
				catch (e)
				{
				}
				return null;
			};

			this.ClosureParams.setData = function(type, _data)
			{
				var _clipboard = (this._e && this._e.clipboardData) ? this._e.clipboardData : window.clipboardData;
				if (!_clipboard || !_clipboard.setData)
					return null;

				var _type = type;
				if (AscBrowser.isIE && (type == 'text' || type == 'text/plain'))
					_type = "Text";

				try
				{
					_clipboard.setData(_type, _data);
				}
				catch (e)
				{
				}

				// CEF's own OS clipboard integration does not work in
				// off-screen-rendering mode under Wayland (see cefview.cpp /
				// qcefview.cpp SetClipboardData for the full explanation), so
				// mirror every write into a native bridge too. Harmless (and a
				// no-op) on platforms/sessions where the browser's own
				// clipboard already works correctly. pushData() calls setData()
				// once per format synchronously within the same checkCopy()
				// batch (no async pieces on this path, unlike Copy_New's image
				// handling), so a microtask flush after that batch completes is
				// safe here.
				if (g_clipboardBase._isNativeClipboardAvailable())
				{
					var bScheduleFlush = !g_clipboardBase._nativeClipboardBuffer;
					g_clipboardBase._nativeClipboardAccumulate(type, _data);
					if (bScheduleFlush)
					{
						Promise.resolve().then(function() {
							g_clipboardBase._nativeClipboardFlush();
						});
					}
				}
			};

			if (!AscBrowser.isIE)
			{
				document.oncopy           = function(e)
				{
					g_clipboardBase._nativeFieldCopy(e);
					if (g_clipboardBase.isUseNewCopy()) {
						if (g_clipboardBase.Api.asc_IsFocus(true) && !g_clipboardBase._isUseMobileNewCopy()) {
							e.preventDefault();
						}
						return g_clipboardBase.Copy_New();
					} else {
						return g_clipboardBase._private_oncopy(e)
					}
				};
				document.oncut            = function(e)
				{
					g_clipboardBase._nativeFieldCopy(e);
					if (g_clipboardBase.isUseNewCopy()) {
						if (g_clipboardBase.Api.asc_IsFocus(true) && !g_clipboardBase._isUseMobileNewCopy()) {
							e.preventDefault();
						}
						return g_clipboardBase.Copy_New(true);
					} else {
						return g_clipboardBase._private_oncut(e)
					}
				};
				document.onpaste          = function(e)
				{
					return g_clipboardBase._dispatchPaste(e);
				};
				document["onbeforecopy"]  = function(e)
				{
					if (!g_clipboardBase.isUseNewCopy()) {
						return g_clipboardBase._private_onbeforecopy(e);
					}
				};
				document["onbeforecut"]   = function(e)
				{
					if (!g_clipboardBase.isUseNewCopy()) {
						return g_clipboardBase._private_onbeforecopy(e);
					}
				};
				document["onbeforepaste"] = function(e)
				{
					return g_clipboardBase._private_onbeforepaste(e);
				};
			}
			else
			{
				document.addEventListener("copy", function(e)
				{
					g_clipboardBase._nativeFieldCopy(e);
					return g_clipboardBase._private_oncopy(e);
				});
				document.addEventListener("cut", function(e)
				{
					g_clipboardBase._nativeFieldCopy(e);
					return g_clipboardBase._private_oncut(e);
				});
				document.addEventListener("paste", function(e)
				{
					return g_clipboardBase._dispatchPaste(e);
				});
				document.addEventListener("beforepaste", function(e)
				{
					return g_clipboardBase._private_onbeforepaste(e);
				});
				document.addEventListener("beforecopy", function(e)
				{
					return g_clipboardBase._private_onbeforecopy(e);
				});
				document.addEventListener("beforecut", function(e)
				{
					return g_clipboardBase._private_onbeforecopy(e);
				});
			}

			if (this.IsCopyCutOnlyInEditable || this.IsPasteOnlyInEditable)
			{
				document.onkeydown = function(e)
				{
					if (!g_clipboardBase.Api.asc_IsFocus(true) || g_clipboardBase.Api.isLongAction())
						return;

					var isAltGr = AscCommon.getAltGr(e);
					if (isAltGr)
						return;

					var isCtrl  = (e.ctrlKey === true || e.metaKey === true);
					var isShift = e.shiftKey;
					var keyCode = e.keyCode;

					if (g_clipboardBase.IsCopyCutOnlyInEditable)
					{
						var bIsBeforeCopyCutEmulate = false;
						var _cut                    = false;
						if (isCtrl && !isShift && (keyCode == 67 || keyCode == 88)) // copy
							bIsBeforeCopyCutEmulate = true;
						if (!isCtrl && isShift && (keyCode == 45 || keyCode == 46)) // cut
						{
							bIsBeforeCopyCutEmulate = true;
							_cut                    = true;
						}

						if (bIsBeforeCopyCutEmulate)
						{
							//g_clipboardBase._private_onbeforecopy_select();

							g_clipboardBase._console_log("emulate_beforecopycut");
							var isEmulate = false;
							try
							{
								isEmulate = _cut ? document.execCommand("beforecut") : document.execCommand("beforecopy");
							}
							catch (err)
							{
							}

							g_clipboardBase._private_onbeforecopy(undefined, !isEmulate);
						}
					}

					if (g_clipboardBase.IsPasteOnlyInEditable)
					{
						var bIsBeforePasteEmulate = false;
						if (isCtrl && keyCode == 86)
							bIsBeforePasteEmulate = true;
						if (!isCtrl && isShift && keyCode == 45)
							bIsBeforePasteEmulate = true;

						if (bIsBeforePasteEmulate)
						{
							g_clipboardBase._console_log("emulate_beforepaste");
							var isEmulate = false;
							try
							{
								isEmulate = document.execCommand("beforepaste");
							}
							catch (err)
							{
							}

							g_clipboardBase._private_onbeforepaste(undefined, !isEmulate);
						}
					}
				};
			}

			this.Check_Copy_New(function (success) {
				t.canUseNewCopy = success;
			});

			if (AscBrowser.isSafari && false)
			{
				this.CommonDiv = this.CommonDiv_Check();

				setInterval(function()
				{
					if (g_clipboardBase.Api.asc_IsFocus(true))
						g_clipboardBase.CommonDiv.focus();

				}, 100);
			}
		},

		IsWorking : function()
		{
			return (this.CopyFlag || this.PasteFlag) ? true : false;
		},

		StartFocus : function()
		{
			// не плодим таймеры
			this.EndFocus(false);

			this.CopyPasteFocus = true;

			// этот метод используется на beforeCopy/Cut/Paste
			// нужно не отдать фокус текстовому полю (до настоящих Copy/Cut/Paste)
			// время ставим с запасом, так как обрубим на конец Copy/Cut/Paste
			this.CopyPasteFocusTimer = setTimeout(function(){
				g_clipboardBase.EndFocus();
			}, 1000);

		},

		EndFocus : function(isFocusToEditor)
		{
			this.CopyPasteFocus = false;
			if (-1 != this.CopyPasteFocusTimer)
			{
				clearTimeout(this.CopyPasteFocusTimer);
				this.CopyPasteFocusTimer = -1;


				if (false !== isFocusToEditor && null != this.inputContext)
				{
					if (this.inputContext.HtmlArea)
						this.inputContext.HtmlArea.focus();
				}
			}
		},

		IsFocus : function()
		{
			return this.CopyPasteFocus;
		},

		CommonDiv_Check : function()
		{
			var ElemToSelect = document.getElementById(this.CommonDivId);
			if (!ElemToSelect)
			{
				ElemToSelect                              = document.createElement("div");
				ElemToSelect.id                           = this.CommonDivId;
				ElemToSelect.className                    = this.CommonDivClassName;
				ElemToSelect.style.position               = "fixed";
				ElemToSelect.style.left                   = '0px';
				ElemToSelect.style.top                    = '-100px';
				ElemToSelect.style.width                  = '10000px';
				ElemToSelect.style.height                 = '100px';
				ElemToSelect.style.overflow               = 'hidden';
				ElemToSelect.style.zIndex                 = -1000;
				ElemToSelect.style.MozUserSelect          = "text";
				ElemToSelect.style.fontFamily             = "onlyofficeDefaultFont";//дефолтовый шрифт
				ElemToSelect.style.fontSize               = "11pt";//дефолтовый размер. значения 0 и тп не подходят - изменяются такие параметры, как line-height
				ElemToSelect.style.color                  = "black";
				ElemToSelect.style["-khtml-user-select"]  = "text";
				ElemToSelect.style["-o-user-select"]      = "text";
				ElemToSelect.style["user-select"]         = "text";
				ElemToSelect.style["-webkit-user-select"] = "text";
				ElemToSelect.setAttribute("contentEditable", this.isCopyOutEnabled() && this.isCopyEnabled());

				var _parent = ("" == this.CommonDivIdParent) ? document.body : document.getElementById(this.CommonDivIdParent);
				_parent.appendChild(ElemToSelect);
			}
			else
			{
				ElemToSelect.setAttribute("contentEditable", this.isCopyOutEnabled() && this.isCopyEnabled());
			}
			return ElemToSelect;
		},

		CommonDiv_Select : function()
		{
			var ElemToSelect = this.CommonDiv;
			if (window.getSelection) // all browsers, except IE before version 9
			{
				var selection     = window.getSelection();
				var rangeToSelect = document.createRange();

				var is_gecko = AscBrowser.isGecko;
				if (is_gecko)
				{
					ElemToSelect.appendChild(document.createTextNode('\xa0'));
					ElemToSelect.insertBefore(document.createTextNode('\xa0'), ElemToSelect.firstChild);
					rangeToSelect.setStartAfter(ElemToSelect.firstChild);
					rangeToSelect.setEndBefore(ElemToSelect.lastChild);
				}
				else
				{
					var aChildNodes = ElemToSelect.childNodes;
					if (aChildNodes.length == 1)
					{
						var elem = aChildNodes[0];
						var wrap = document.createElement("b");
						wrap.setAttribute("style", "font-weight:normal; background-color: transparent; color: transparent;");
						elem = ElemToSelect.removeChild(elem);
						wrap.appendChild(elem);
						ElemToSelect.appendChild(wrap);
					}
					rangeToSelect.selectNodeContents(ElemToSelect);
				}

				selection.removeAllRanges();
				selection.addRange(rangeToSelect);
			}
			else
			{
				if (document.body.createTextRange) // Internet Explorer
				{
					var rangeToSelect = document.body.createTextRange();
					rangeToSelect.moveToElementText(ElemToSelect);
					rangeToSelect.select();
				}
			}
		},

		CommonDiv_Start : function()
		{
			this.ClosureParams.overflowBody = document.body.style.overflow;
			document.body.style.overflow    = 'hidden';

			this.ClosureParams.backgroundcolorBody  = document.body.style["background-color"];
			document.body.style["background-color"] = "transparent";

			var ElemToSelect           = this.CommonDiv;
			ElemToSelect.style.display = "block";

			while (ElemToSelect.hasChildNodes())
				ElemToSelect.removeChild(ElemToSelect.lastChild);

			document.body.style.MozUserSelect = "text";
			delete document.body.style["-khtml-user-select"];
			delete document.body.style["-o-user-select"];
			delete document.body.style["user-select"];
			document.body.style["-webkit-user-select"] = "text";

			ElemToSelect.style.MozUserSelect = "all";
		},

		CommonDiv_End : function()
		{
			var ElemToSelect = this.CommonDiv;

			if (ElemToSelect)
			{
                ElemToSelect.style.display       = AscBrowser.isSafari ? "block" : "none";
                ElemToSelect.style.MozUserSelect = "none";
			}
			document.body.style.MozUserSelect          = "none";
			document.body.style["-khtml-user-select"]  = "none";
			document.body.style["-o-user-select"]      = "none";
			document.body.style["user-select"]         = "none";
			document.body.style["-webkit-user-select"] = "none";
			document.body.style["background-color"] = this.ClosureParams.backgroundcolorBody;
			document.body.style.overflow = this.ClosureParams.overflowBody;

			this.CopyFlag = false;
			this.bCut = false;
			this.EndFocus();
		},

		CommonDiv_Copy : function()
		{
			this.CopyFlag  = true;
			this.CommonDiv = this.CommonDiv_Check();

			this.CommonDiv_Start();

			this.ClosureParams.isDivCopy = true;
			this.DivOnCopyHtmlPresent = false;
			this.DivOnCopyText = "";
			this.LastCopyBinary = null;
			this.checkCopy(AscCommon.c_oAscClipboardDataFormat.Text | AscCommon.c_oAscClipboardDataFormat.Html | AscCommon.c_oAscClipboardDataFormat.Internal);
			this.ClosureParams.isDivCopy = false;

			if (!this.DivOnCopyHtmlPresent && this.DivOnCopyText != "")
			{
				this.CommonDiv.innerHTML = this.DivOnCopyText;
			}

			this.DivOnCopyHtmlPresent = false;
			this.DivOnCopyText = "";

			this.CommonDiv_Select();

			window.setTimeout(function()
			{

				g_clipboardBase.CommonDiv_End();

			}, 0);
		},

		CommonDiv_Execute_CopyCut : function()
		{
			if (this.IsCopyCutOnlyInEditable)
			{
				this._private_onbeforecopy(undefined, true);
			}
		},

		CommonIframe_PasteStart : function(_html_data, text_data, getHtmlElemCallback)
		{
			var ifr = document.getElementById(this.CommonIframeId);
			if (!ifr)
			{
				ifr                = document.createElement("iframe");
				ifr.name           = this.CommonIframeId;
				ifr.id             = this.CommonIframeId;
				ifr.style.position = 'absolute';
				ifr.style.top      = '-100px';
				ifr.style.left     = '0px';
				ifr.style.width    = '10000px';
				ifr.style.height   = '100px';
				ifr.style.overflow = 'hidden';
				ifr.style.zIndex   = -1000;
				ifr.setAttribute("sandbox", "allow-same-origin");
				document.body.appendChild(ifr);

				this.CommonIframe = ifr;
			}
			else
				ifr.style.width = '10000px';

			var frameWindow = window.frames[this.CommonIframeId];
			if (frameWindow)
			{
				frameWindow.document.open();
				frameWindow.document.write(_html_data);
				frameWindow.document.close();
				if (null != frameWindow.document && null != frameWindow.document.body)
				{
					ifr.style.display = "block";
					if (getHtmlElemCallback)
					{
						getHtmlElemCallback(frameWindow.document.body, text_data, ifr);
						getHtmlElemCallback = null;
					}
					else
					{
						this.pastedFrom = definePastedFrom(frameWindow.document);
						this.Api.asc_PasteData(AscCommon.c_oAscClipboardDataFormat.HtmlElement, frameWindow.document.body, ifr, text_data);
					}
				}
			}

			ifr.style.width = '100px';

			getHtmlElemCallback && getHtmlElemCallback(null);
			g_clipboardBase.Paste_End();
		},

		// For a paste that runs after the paste event has returned and CommonIframe_PasteEnd has hidden the iframe:
		// lay it out again as during the event, so its computed styles are available
		CommonIframe_PasteShow : function()
		{
			if (this.CommonIframe)
			{
				this.CommonIframe.style.width = '10000px';
				this.CommonIframe.style.display = "block";
			}
		},

		CommonIframe_PasteHide : function()
		{
			if (this.CommonIframe)
				this.CommonIframe.style.width = '100px';
			this.CommonIframe_PasteEnd();
		},

		CommonIframe_PasteEnd : function()
		{
			if (this.CommonIframe && this.CommonIframe.style.display != "none")
			{
				this.CommonIframe.blur();
				this.CommonIframe.style.display = "none";
			}
		},

		Paste_End : function()
		{
			this.CommonIframe_PasteEnd();
			this.Api.decrementCounterLongAction();
			this.PasteFlag = false;
			this.EndFocus();
			if(this.needClearBuffer) {
				this.ClearBuffer();
				this.needClearBuffer = false;
			}
		},

		// --- Native clipboard bridge -------------------------------------
		// CEF's own OS clipboard integration is broken in off-screen-rendering
		// mode under Wayland: Chromium's clipboard needs a real wl_surface +
		// input serial to claim ownership, which OSR mode never has (Qt owns
		// the only real window). Copy/paste is bridged through
		// window.AscDesktopEditor.nativeClipboardWrite (fire-and-forget,
		// desktop-sdk/.../cefwrapper/client_renderer_wrapper.cpp) and
		// window.cefQuery("clipboard_read") (request/response, handled by
		// CClipboardQueryHandler in desktop-sdk/.../src/cefview.cpp) to
		// whichever real OS clipboard the platform widget provides -- see
		// QCefView::SetClipboardData / GetClipboardData.
		//
		// Requires window.RendererProcessVariable.isWayland explicitly, not
		// just the presence of window.AscDesktopEditor/nativeClipboardWrite/
		// cefQuery -- those exist on every desktop platform, not just
		// Wayland OSR. Without the explicit check this bridge activated on
		// X11/Windows too, racing the ordinary navigator.clipboard.write()
		// path (Copy_New below) against nativeClipboardWrite for the same
		// OS clipboard -- whichever finished last won, nondeterministically.
		_isNativeClipboardAvailable : function()
		{
			return !!(window["RendererProcessVariable"] && window["RendererProcessVariable"]["isWayland"] &&
				window["AscDesktopEditor"] && window["AscDesktopEditor"]["nativeClipboardWrite"] && window["cefQuery"]);
		},

		// Both copy paths (legacy pushData()/ClosureParams.setData(), and
		// Copy_New() below) build up several formats (text/plain, text/html,
		// text/x-custom, and -- Copy_New only -- an asynchronously-converted
		// image/png) before the clipboard write should actually happen.
		// Accumulate into a shared buffer; callers are responsible for calling
		// _nativeClipboardFlush() once everything they have is in it, so an
		// async piece (the image conversion) can't race a flush that already
		// fired for the synchronous pieces and clobber them.
		_nativeClipboardAccumulate : function(type, data)
		{
			if (!this._isNativeClipboardAvailable())
				return;

			if (!this._nativeClipboardBuffer)
				this._nativeClipboardBuffer = {};

			this._nativeClipboardBuffer[type] = data;
		},

		_nativeClipboardFlush : function()
		{
			var buffer = this._nativeClipboardBuffer;
			this._nativeClipboardBuffer = null;
			if (buffer && this._isNativeClipboardAvailable())
				window["AscDesktopEditor"]["nativeClipboardWrite"](JSON.stringify(buffer));
		},

		// Fetches the native OS clipboard as {"text/plain":..., "text/html":...,
		// "text/x-custom":...} (any subset, matching whatever was actually on
		// the clipboard). Returns a Promise resolving to null on failure/timeout
		// so callers can fall back to whatever CEF's own (likely empty/stale)
		// clipboard read would otherwise give them.
		_nativeClipboardRead : function()
		{
			if (!this._isNativeClipboardAvailable())
				return Promise.resolve(null);

			return new Promise(function(resolve) {
				// resolve() is a no-op on any call after the first, so the
				// timeout firing after onSuccess/onFailure already settled
				// the promise is harmless -- this exists purely to bound
				// the wait if the native side never calls back at all
				// (previously nothing did: the doc comment above already
				// promised "failure/timeout" but no timeout ever existed).
				var timeoutId = setTimeout(function() {
					resolve(null);
				}, 2000);

				// Quoted keys: this object is read by CEF's native cefQuery, so
				// Closure ADVANCED must not rename its properties.
				window["cefQuery"]({
					"request" : "clipboard_read",
					"persistent" : false,
					"onSuccess" : function(response) {
						clearTimeout(timeoutId);
						try
						{
							resolve(response ? JSON.parse(response) : null);
						}
						catch (e)
						{
							resolve(null);
						}
					},
					"onFailure" : function() {
						clearTimeout(timeoutId);
						resolve(null);
					}
				});
			});
		},

		// Paste driven by the native bridge, mirroring _private_onpaste's
		// format-priority chain (internal fragment -> html -> plain text) but
		// against pre-fetched data instead of a live ClipboardEvent (the native
		// fetch is async; DOM paste handlers are not, hence the separate
		// function rather than threading a Promise through _private_onpaste).
		// A pasted external image already arrives as a data-URL PNG (see
		// QCefView::GetClipboardData), so it's wrapped as an <img> and handed
		// to the same CommonIframe_PasteStart() path _private_onpaste already
		// uses for raw clipboard image items, instead of duplicating that
		// image-specific handling here.
		NativePaste : function()
		{
			var t = this;
			if (!this.Api.asc_IsFocus(true) || this.Api.isLongAction())
				return;

			this._nativeClipboardRead().then(function(data) {
				if (!data)
					return;

				t.PasteFlag = true;
				t.Api.incrementCounterLongAction();
				t.pastedFrom = null;

				var _internal = data["text/x-custom"];
				if (_internal && _internal.indexOf("asc_internalData2;") === 0)
				{
					t.Api.asc_PasteData(AscCommon.c_oAscClipboardDataFormat.Internal, _internal.substr("asc_internalData2;".length), null, data["text/plain"]);
					t.Paste_End();
					return;
				}

				var _html = data["text/html"];
				if (_html)
				{
					var nIndex = _html.indexOf("</html>");
					if (-1 != nIndex)
						_html = _html.substring(0, nIndex + "</html>".length);
					t.CommonIframe_PasteStart(_html, data["text/plain"]);
					return;
				}

				var _image = data["image/png"];
				if (_image)
				{
					t.CommonIframe_PasteStart("<html><body><img src=\"data:image/png;base64," + _image + "\"/></body></html>");
					return;
				}

				var _text = data["text/plain"];
				if (_text)
				{
					t.Api.asc_PasteData(AscCommon.c_oAscClipboardDataFormat.Text, _text);
					t.Paste_End();
					return;
				}

				t.Paste_End();
			});
		},

		// Shared entry point for both paste event wiring paths below: use the
		// native bridge when available (real Wayland-safe data), otherwise
		// fall back to the existing browser-clipboard-event based paste.
		_dispatchPaste : function(e)
		{
			// Same early-out as _private_onpaste: when the editor doesn't have
			// focus (comment box, search field, dialog inputs) leave the event
			// alone so the default paste into that element still happens.
			if (this._isNativeClipboardAvailable())
			{
				if (this.Api.asc_IsFocus(true))
				{
					e.preventDefault();
					this.NativePaste();
					return false;
				}
				// A text field outside the document (comment box, search,
				// dialog inputs). Chromium's own clipboard is empty here, so
				// insert the native clipboard's plain text ourselves.
				if (this._isEditableField(e.target))
				{
					e.preventDefault();
					this._nativePasteIntoField(e.target);
					return false;
				}
			}
			return this._private_onpaste(e);
		},
		_isEditableField : function(el)
		{
			if (!el)
				return false;
			if (el.isContentEditable)
				return !el.closest || !el.closest("[readonly]");
			var tag = el.tagName ? el.tagName.toLowerCase() : "";
			if (tag === "textarea")
				return !el.readOnly && !el.disabled;
			if (tag === "input")
			{
				var t = (el.type || "text").toLowerCase();
				return !el.readOnly && !el.disabled &&
					(t === "text" || t === "search" || t === "email" || t === "url" || t === "tel" || t === "password" || t === "number");
			}
			return false;
		},

		_nativePasteIntoField : function(el)
		{
			this._nativeClipboardRead().then(function(data) {
				var text = data && data["text/plain"];
				if (!text)
					return;
				if (document.activeElement !== el && el.focus)
					el.focus();
				// execCommand keeps the field's undo stack and fires "input",
				// so web-apps sees the change like a normal paste.
				if (!document.execCommand("insertText", false, text) && "value" in el)
				{
					var s0 = el.selectionStart, s1 = el.selectionEnd;
					el.value = el.value.substring(0, s0) + text + el.value.substring(s1);
					el.selectionStart = el.selectionEnd = s0 + text.length;
					el.dispatchEvent(new Event("input", {bubbles : true}));
				}
			});
		},

		// Copy/cut from a text field outside the document: Chromium writes only
		// to its own (Wayland-detached) clipboard, so mirror the selection to
		// the native one. The default action still runs.
		_nativeFieldCopy : function(e)
		{
			if (!this._isNativeClipboardAvailable() || this.Api.asc_IsFocus(true))
				return;
			var el = e.target, text = "";
			if (el && (el.tagName === "INPUT" || el.tagName === "TEXTAREA"))
			{
				if (el.type === "password")
					return;
				text = el.value.substring(el.selectionStart, el.selectionEnd);
			}
			else if (window.getSelection)
			{
				text = window.getSelection().toString();
			}
			if (text)
				window["AscDesktopEditor"]["nativeClipboardWrite"](JSON.stringify({"text/plain" : text}));
		},
		// -------------------------------------------------------------------

		pushData : function(_format, _data)
		{
			this.lastCopyPush(_format, _data)

			if (this.ClosureParams.isDivCopy === true)
			{
				if (!this.isCopyOutEnabled() || !this.isCopyEnabled())
					return;

				if (_format == AscCommon.c_oAscClipboardDataFormat.Html)
				{
					this.CommonDiv.innerHTML = _data;
					this.DivOnCopyHtmlPresent = true;
				}

				if (_format == AscCommon.c_oAscClipboardDataFormat.Text)
					this.DivOnCopyText = _data;

				return;
			}

			var _data_format = "";
			switch (_format)
			{
				case AscCommon.c_oAscClipboardDataFormat.Html:
					_data_format = "text/html";
					break;
				case AscCommon.c_oAscClipboardDataFormat.Text:
					_data_format = "text/plain";
					break;
				case AscCommon.c_oAscClipboardDataFormat.Internal:
					_data_format = "text/x-custom";
					break;
				default:
					break;
			}

			if (_data_format != "" && _data !== null && this.isCopyOutEnabled() && this.isCopyEnabled())
			{
				if (_data_format == "text/x-custom")
					this.ClosureParams.setData(_data_format, "asc_internalData2;" + _data);
				else
					this.ClosureParams.setData(_data_format, _data);
			}
		},

		isSupportExecCommand : function(type)
		{
			if (AscCommon.AscBrowser.isSafariMacOs && !AscCommon.AscBrowser.isAppleDevices)
				return false;
			return true;
		},

		isUseNewCopy : function()
		{
			if (navigator.clipboard && this.canUseNewCopy) {

				if (window["AscDesktopEditor"] && window["AscDesktopEditor"]["getEngineVersion"])
				{
					let nVersion = window["AscDesktopEditor"]["getEngineVersion"]();
					if (nVersion < 109)
						return false;
				}

				return true;
			}
			if (this._isUseMobileNewCopy())
			{
				return true;
			}
			return false;
		},

		_isUseMobileNewCopy : function()
		{
			if (this.Api.isMobileVersion)
			{
				if (this.Api.isViewMode || this.Api.isRestrictionView())
					return true;
			}
			return false;
		},

		isUseNewPaste : function()
		{
			return window["TestUseNewPaste"];
		},

		Button_Copy_New : function(isCut)
		{
			return this.Copy_New(isCut, true);
		},

		Copy_New : function(isCut, isButtonCopy)
		{
			let oThis = this;
			if (!this.isCopyEnabled()) {
				this.SendCopyDisabledEvent();
				return true;
			}
			//todo add check on mobile version, because before all work without focus check
			if (!this.Api.asc_IsFocus(true) && !isButtonCopy && !this._isUseMobileNewCopy()) {
				return;
			}
			if (navigator.clipboard)
			{
				this.LastCopyBinary = null;
				let copy_data = {
					data : {},
					pushData: function (format, value) {
						oThis.lastCopyPush(format, value);
						this.data[format] = value;
					}
				};

				try
				{
					this.bCut = isCut;

					this.Api.asc_CheckCopy(copy_data, c_oAscClipboardDataFormat.Text | c_oAscClipboardDataFormat.Html | c_oAscClipboardDataFormat.Internal | c_oAscClipboardDataFormat.Image);

					let clipboardData = {};
					if (copy_data.data[c_oAscClipboardDataFormat.Text]) {
						clipboardData["text/plain"] = new Blob([copy_data.data[c_oAscClipboardDataFormat.Text]], {type: "text/plain"});
					}
					if (copy_data.data[c_oAscClipboardDataFormat.Html]) {
						clipboardData["text/html"] = new Blob([copy_data.data[c_oAscClipboardDataFormat.Html]], {type: "text/html"});
					}
					if (copy_data.data[c_oAscClipboardDataFormat.Image]) {
						clipboardData["image/png"] = new Blob(copy_data.data[c_oAscClipboardDataFormat.Image], {type: "image/png"});
					}

					//don't put custom format, because FF don't write all in clipboard, if we try write custom format
					//"web text/x-custom" : new Blob(["asc_internalData2;" + copy_data.data[c_oAscClipboardDataFormat.Internal]], {type: "web text/x-custom"})

					if (this.isCopyOutEnabled()) {
						const data = [new ClipboardItem(clipboardData)];
						navigator.clipboard.write(data).then(function(){},function(){});

						// This is the app's actual active copy path (isUseNewCopy() is
						// true whenever CEF's engine version is >= 109, which this app
						// always runs), so the native bridge is fed from here, not just
						// the legacy ClosureParams.setData path. Unlike the browser
						// clipboard.write() above, our own bridge has no Firefox-style
						// restriction, so the internal fragment travels too -- see
						// _nativeClipboardAccumulate for the shared write path.
						if (this._isNativeClipboardAvailable())
						{
							if (copy_data.data[c_oAscClipboardDataFormat.Text])
								this._nativeClipboardAccumulate("text/plain", copy_data.data[c_oAscClipboardDataFormat.Text]);
							if (copy_data.data[c_oAscClipboardDataFormat.Html])
								this._nativeClipboardAccumulate("text/html", copy_data.data[c_oAscClipboardDataFormat.Html]);
							if (copy_data.data[c_oAscClipboardDataFormat.Internal])
								this._nativeClipboardAccumulate("text/x-custom", "asc_internalData2;" + copy_data.data[c_oAscClipboardDataFormat.Internal]);
							if (clipboardData["image/png"])
							{
								// Async (Blob conversion), so flush only once this
								// resolves -- otherwise a flush for the synchronous
								// text/html/internal pieces above would race ahead
								// and the image would arrive in a second, separate
								// native write that clobbers them (each write
								// replaces the whole native clipboard contents).
								clipboardData["image/png"].arrayBuffer().then(function(buf) {
									let binary = "";
									let bytes = new Uint8Array(buf);
									for (let i = 0; i < bytes.length; ++i)
										binary += String.fromCharCode(bytes[i]);
									oThis._nativeClipboardAccumulate("image/png", window.btoa(binary));
									oThis._nativeClipboardFlush();
								});
							}
							else
							{
								this._nativeClipboardFlush();
							}
						}
					}

					if (isCut === true)
						this.Api.asc_SelectionCut();

					this.bCut = false;

					this.SendCopyEvent();

					return true;
				}
				catch (e)
				{
				}
			}
			return false;
		},

		Check_Paste_New : function(callback)
		{
			if (navigator.clipboard)
			{
				if (navigator.permissions && navigator.permissions.query)
				{
					navigator.permissions.query({ name: 'clipboard-read' })
						.then(function(result) {
							if (result.state === 'denied')
							{
								console.warn('Clipboard read permission denied');
								return false;
							}

							callback(true);
						})
						.catch(function(error) {
							console.error('Failed to query clipboard permissions:', error);
							callback(false);
						});

					return true;
				}
				else
				{
					callback(false);
					return true;
				}
			}
			return false;
		},

		Check_Copy_New : function(callback)
		{
			if (navigator.clipboard)
			{
				if (navigator.permissions && navigator.permissions.query)
				{
					navigator.permissions.query({ name: 'clipboard-write' })
						.then(function(result) {
							if (result.state === 'denied')
							{
								callback && callback(false);
								return false;
							}
							callback && callback(true);
						})
						.catch(function() {
							callback && callback(false);
						});

					return true;
				}
				else
				{
					callback && callback(true);
					return true;
				}
			}
			callback && callback(false);
			return false;
		},

		Button_Paste_New : function()
		{
			if (navigator.clipboard)
			{
				try
				{
					navigator.clipboard.read()
						.then(function(items){

							var paste_data = {};
							var item = items[0];
							var Api = this.Api;

							function getData(item, type) {
								if (item.types.includes(type))
									return item.getType(type);
								return Promise.resolve({text : Promise.resolve(undefined)});
							}

							getData(item, "web text/x-custom")
								.then(function(value){ return value.text(); })
								.then(function(value){
									paste_data[c_oAscClipboardDataFormat.Internal] = value;
									return getData(item, "text/html");
								})
								.then(function(value){ return value.text(); })
								.then(function(value){
									paste_data[c_oAscClipboardDataFormat.Html] = value;
									return getData(item, "text/plain");
								})
								.then(function(value){ return value.text(); })
								.then(function(value){
									paste_data[c_oAscClipboardDataFormat.Text] = value;
								})
								.then(function(){

									if (undefined !== paste_data[AscCommon.c_oAscClipboardDataFormat.Internal])
									{
										Api.asc_PasteData(AscCommon.c_oAscClipboardDataFormat.Internal,
											paste_data[AscCommon.c_oAscClipboardDataFormat.Internal].substr("asc_internalData2;".length),
											null,
											paste_data[AscCommon.c_oAscClipboardDataFormat.Text] || "");
										return;
									}

									if (undefined !== paste_data[AscCommon.c_oAscClipboardDataFormat.Html])
									{
										this.CommonIframe_PasteStart(paste_data[AscCommon.c_oAscClipboardDataFormat.Html],
											paste_data[AscCommon.c_oAscClipboardDataFormat.Text] || "");
										return false;
									}

									if (undefined !== paste_data[AscCommon.c_oAscClipboardDataFormat.Text])
									{
										Api.asc_PasteData(AscCommon.c_oAscClipboardDataFormat.Text,
											paste_data[AscCommon.c_oAscClipboardDataFormat.Text]);
										return false;
									}

								})
								.catch(function(){});
						}).catch(function(e){
						});

					return true;
				}
				catch (e)
				{
				}
			}
			return false;
		},

		Get_Clipboard_Data : function(callback)
		{
			if (!navigator.clipboard) {
				callback && callback(null);
				return false;
			}

			this.Check_Paste_New(function (success) {
				if (!success) {
					return false;
				}

				try {
					navigator.clipboard.read()
						.then(function(items){
							if (!items || items.length === 0)
							{
								return;
							}

							var item = items[0];
							var paste_data = {};

							function getData(item, type, notGetText) {
								if (item.types.includes(type))
								{
									return item.getType(type).then(function(blob){
										return notGetText ? blob : blob.text();
									});
								}
								return Promise.resolve(undefined);
							}

							getData(item, "web text/x-custom")
								.then(function(value){
									paste_data[c_oAscClipboardDataFormat.Internal] = value;
									return getData(item, 'image/png', true);
								})
								.then(function(value){
									if (value) {
										paste_data[c_oAscClipboardDataFormat.Image] = new File([value], "image.png");
									}
									return getData(item, "text/html");
								})
								.then(function(value){
									paste_data[c_oAscClipboardDataFormat.Html] = value;
									return getData(item, "text/plain");
								})
								.then(function(value){
									paste_data[c_oAscClipboardDataFormat.Text] = value;
								})
								.then(function(){
									callback && callback(paste_data);
								})
								.catch(function(e){
									callback && callback(null);
								});
						})
						.catch(function(e){
							callback && callback(null);
						});

					return true;
				} catch (e) {
					callback && callback(null);
					return false;
				}
			});
		},

		initSpecialPasteData: function (callback) {
			AscCommon.g_specialPasteHelper.Clean_SpecialPasteObj();

			this.Get_Clipboard_Data(function (paste_data) {
				let _format, data1, data2;
				let _callback = function (_data1, _text_data, _data2) {
					AscCommon.g_specialPasteHelper.specialPasteData._format = _format;
					AscCommon.g_specialPasteHelper.specialPasteData.data1 = _data1 ? _data1 : data1;
					AscCommon.g_specialPasteHelper.specialPasteData.data2 = _data2 ? _data2 : data2;
					AscCommon.g_specialPasteHelper.specialPasteData.text_data = _text_data;
					callback();
				};

				if (!paste_data) {
					_callback();
				}

				if (undefined !== paste_data[AscCommon.c_oAscClipboardDataFormat.Image]) {
					AscCommon.g_specialPasteHelper.specialPasteData.images = [paste_data[AscCommon.c_oAscClipboardDataFormat.Image]];
				}

				if (undefined !== paste_data[AscCommon.c_oAscClipboardDataFormat.Internal])
				{
					_format = AscCommon.c_oAscClipboardDataFormat.Internal;
					data1 = paste_data[AscCommon.c_oAscClipboardDataFormat.Internal].substr("asc_internalData2;".length);
					data2 = paste_data[AscCommon.c_oAscClipboardDataFormat.Text] || "";
					_callback();
					return;
				}

				if (undefined !== paste_data[AscCommon.c_oAscClipboardDataFormat.Html])
				{
					_format = AscCommon.c_oAscClipboardDataFormat.HtmlElement;
					AscCommon.g_clipboardBase.CommonIframe_PasteStart(paste_data[AscCommon.c_oAscClipboardDataFormat.Html],
						paste_data[AscCommon.c_oAscClipboardDataFormat.Text] || "", _callback);
					return;
				}

				if (undefined !== paste_data[AscCommon.c_oAscClipboardDataFormat.Text])
				{
					_format = AscCommon.c_oAscClipboardDataFormat.Text;
					data1 = paste_data[AscCommon.c_oAscClipboardDataFormat.Text];
					_callback();
				}

			});
		},

		Button_Copy : function(oldCopy)
		{
			if (!this.isCopyEnabled()) {
				this.SendCopyDisabledEvent();
				return;
			}
			if (window["AscDesktopEditor"])
			{
				window["asc_desktop_copypaste"](this.Api, "Copy");
				return true;
			}

			if (window["NATIVE_EDITOR_ENJINE"])
				return false;
			
			if (this.isUseNewCopy() && !oldCopy)
			{
				if (this.Button_Copy_New()) {
					return true;
				}
			}

			if (this.inputContext)
			{
                if (this.inputContext.isHardCheckKeyboard)
                    this.inputContext.enableVirtualKeyboard_Hard();

                this.inputContext.HtmlArea.focus();
            }
			this.Api.asc_enableKeyEvents(true, true);

			this.CommonDiv_Execute_CopyCut();
			var _ret = false;
			try
			{
				if (this.isSupportExecCommand("copy"))
					_ret = document.execCommand("copy");
			}
			catch (err)
			{
				_ret = false;
			}
			if (!_ret)
			{
				//　копирования не было
				this.LastCopyBinary = null;
				this.checkCopy(AscCommon.c_oAscClipboardDataFormat.Text | AscCommon.c_oAscClipboardDataFormat.Html | AscCommon.c_oAscClipboardDataFormat.Internal);
			}
			return  _ret;
		},

		Button_Cut : function()
		{
			if (window["AscDesktopEditor"])
			{
				window["asc_desktop_copypaste"](this.Api, "Cut");
				return true;
			}

			if (window["NATIVE_EDITOR_ENJINE"])
				return false;
			
			if (this.isUseNewCopy())
			{
				if (this.Button_Copy_New(true))
					return true;
			}

			if (this.inputContext)
			{
                if (this.inputContext.isHardCheckKeyboard)
                    this.inputContext.enableVirtualKeyboard_Hard();

                this.inputContext.HtmlArea.focus();
            }
			this.Api.asc_enableKeyEvents(true, true);

			this.CommonDiv_Execute_CopyCut();
			var _ret = false;
			try
			{
				if (this.isSupportExecCommand("cut"))
					_ret = document.execCommand("cut");
			}
			catch (err)
			{
				_ret = false;
			}
			if (!_ret)
			{
				//　копирования не было
				this.LastCopyBinary = null;
				this.bCut = true;
				this.checkCopy(AscCommon.c_oAscClipboardDataFormat.Text | AscCommon.c_oAscClipboardDataFormat.Html | AscCommon.c_oAscClipboardDataFormat.Internal);

				this.Api.asc_SelectionCut();
				this.bCut = false;
			}
			return _ret;
		},

		Button_Paste : function()
		{
			if (window["AscDesktopEditor"])
			{
				window["asc_desktop_copypaste"](this.Api, "Paste");
				return true;
			}

			if (window["NATIVE_EDITOR_ENJINE"])
				return false;

			let oThis = this;
			if (this.isUseNewPaste())
			{
				this.Check_Paste_New(function (success) {
					if (success) {
						if (!oThis.Button_Paste_New()) {
							return doPaste();
						}
					} else {
						return doPaste();
					}
				})
			} else {
				return doPaste();
			}

			function doPaste() {
				if (oThis.inputContext)
				{
					if (oThis.inputContext.isHardCheckKeyboard)
						oThis.inputContext.enableVirtualKeyboard_Hard();

					oThis.inputContext.HtmlArea.focus();
				}
				oThis.Api.asc_enableKeyEvents(true, true);

				var _ret = false;
				try
				{
					if (oThis.isSupportExecCommand("paste"))
						_ret = document.execCommand("paste");
				}
				catch (err)
				{
					_ret = false;
				}

				if (!_ret && null != oThis.LastCopyBinary)
				{
					var _isInternal = false;
					var _internal_data = null;
					var _text_data = null;
					for (var i = 0; i < oThis.LastCopyBinary.length; i++)
					{
						if (c_oAscClipboardDataFormat.Internal === oThis.LastCopyBinary[i].type)
						{
							_internal_data = oThis.LastCopyBinary[i].data;
							_isInternal = true;
						}
						else if (c_oAscClipboardDataFormat.Text === oThis.LastCopyBinary[i].type)
						{
							_text_data = oThis.LastCopyBinary[i].data;
						}
					}
					if (_isInternal)
					{
						oThis.Api.asc_PasteData(AscCommon.c_oAscClipboardDataFormat.Internal, _internal_data, null, _text_data);
					}
					else if (oThis.LastCopyBinary.length > 0)
					{
						oThis.Api.asc_PasteData(oThis.LastCopyBinary[0].type, oThis.LastCopyBinary[0].data, null, _text_data);
					}
				}
				return _ret;
			}
		},

		ClearBuffer: function() {
			let oThis = this;
			if (this.isUseNewCopy() && navigator.clipboard && navigator.clipboard.writeText) {
				navigator.clipboard.writeText('')
					.then(function() {
						oThis.LastCopyBinary = null;
					})
					.catch(function(err) {
						oThis.ClearBufferOld();
					});
			} else {
				this.ClearBufferOld();
			}
		},

		ClearBufferOld: function() {
			if (-1 != this.clearBufferTimerId) {
				clearTimeout(this.clearBufferTimerId);
			}
			this.clearBufferTimerId = setTimeout(function(){
				if (AscCommon.g_clipboardBase) {
					AscCommon.g_clipboardBase.clearBufferTimerId = -1;
				}
			}, 500);

			this.Button_Copy(true);
		},

		isCopyOutEnabled : function()
		{
			if (this.Api && this.Api.isCopyOutEnabled)
				return this.Api.isCopyOutEnabled();
			return true;
		},

		isCopyEnabled : function()
		{
			if (this.Api && this.Api.isCopyEnabled)
				return this.Api.isCopyEnabled();
			return true;
		},


		ChangeLastCopy : function(arr)
		{
			if (arr) {
				this.LastCopyBinary = null;
				for (let i = 0; i < arr.length; i++) {
					this.lastCopyPush(arr[i].type, arr[i].data);
				}
			}
		},

		SendCopyEvent : function () {
			if (this.Api && this.Api.broadcastChannel && this.isCopyOutEnabled()) {
				let obj = {
					type: "ClipboardChange",
					data: this.LastCopyBinary,
					editor: this.Api.getEditorId()
				};
				this.Api.broadcastChannel.postMessage(obj);
			}
		},

		lastCopyPush : function (_format, _data) {
			if (null == this.LastCopyBinary)
				this.LastCopyBinary = [];
			this.LastCopyBinary.push({ type: _format, data : _data });
		},

		SendCopyDisabledEvent : function () {
			if (this.Api) {
				this.Api.sendEvent("asc_onError", c_oAscError.ID.CopyDisabled, c_oAscError.Level.NoCritical);
			}
		},
	};

	function definePastedFrom(doc)
	{
		if(!doc)
		{
			return null;
		}
		var res = null;
		var metaTags = doc.getElementsByTagName("meta");
		for (var i = 0; i < metaTags.length; i++)
		{
			if ("ProgId" === metaTags[i].getAttribute("name"))
			{
				var content = metaTags[i].getAttribute("content");
				if(null !== content)
				{
					if(content.startsWith("Word"))
					{
						res = c_oClipboardPastedFrom.Word;
					}
					else if(content.startsWith("Excel"))
					{
						res = c_oClipboardPastedFrom.Excel;
					}
					else if(content.startsWith("PowerPoint"))
					{
						res = c_oClipboardPastedFrom.PowerPoint;
					}
				}
			}
		}
		return res;
	}


	const specialPasteElemHeight = 22;
	const specialPasteElemWidth = 33;
	function CSpecialPasteHelper()
	{
		this.Api = null;

		//special paste
		this.specialPasteData = {};//данные последней вставки перед специальной вставкой

		//параметры специальной вставки из меню.используется класс для EXCEL СSpecialPasteProps. чтобы не протаскивать через все вызываемые функции, добавил это свойство
		this.specialPasteProps = null;

		this.showSpecialPasteButton = false;//нужно показывать или нет кнопку специальной вставки
		this.buttonInfo = new Asc.SpecialPasteShowOptions();//параметры кнопки специальной вставки - позиция. нужно при прокрутке документа, изменения масштаба и тп

		this.specialPasteStart = false;//если true, то в данный момент выполняется специальная вставка
		this.pasteStart = false;//идет процесс вставки, выставится в false только после полного ее окончания(загрузка картинок и шрифтов)

		this.bIsEndTransaction = false;//временный флаг для excel. TODO пересмотреть!

		this.showButtonIdParagraph = null;
		this.endRecalcDocument = false;//для документов, закончен ли пересчет документа. нужно, чтобы грамотно рассчитать позицию иконки с/в
		this.doNotShowButton = false;
		this.visiblePasteButton = true;

		//активный диапазон до первой вставки
		this.selectionRange = null;

		//добавил флаг для возможности применения друг за другом нескольких математических операций(paste special)
		//если данный флаг выставлен в true и делается новая математическая операция
		this.isAppliedOperation = false;

		//избегаем повторных ошибок при вставке от формул
		this._formulaError = null;
	}

	CSpecialPasteHelper.prototype = {
		Init : function(_api) {
			this.Api = _api;
		},

		Special_Paste : function(props, isPasteOptions)
		{
			this.Api.asc_SpecialPasteData(props, isPasteOptions);
			return true;
		},
		
		Clean_SpecialPasteObj : function()
		{
			this.specialPasteData = {};
		},
		
		Special_Paste_Start : function()
		{
			this.specialPasteStart = true;

			//для того, чтобы были доступны скомпилированые стили во время вставки
			if (g_clipboardBase.CommonIframe && g_clipboardBase.CommonIframe.style.display != "block")
			{
				g_clipboardBase.CommonIframe.style.display = "block";
			}
		},
		
		Special_Paste_End : function()
		{
			this.specialPasteStart = false;

			if (g_clipboardBase.CommonIframe && g_clipboardBase.CommonIframe.style.display != "none")
			{
				g_clipboardBase.CommonIframe.style.display = "none";
			}
		},
		
		Paste_Process_Start : function(doNotShowButton)
		{
			if(doNotShowButton)
			{
				this.Special_Paste_Hide_Button();
			}
			this.pasteStart = true;
			this._formulaError = null;

			AscFonts.IsCheckSymbols = true;
		},

		Special_Paste_Hide_Button: function()
		{
			this.doNotShowButton = true;
		},

		Paste_Process_End : function(checkEnd)
		{
			// при открытии хтмл не инициализируется. так как нет никакого ввода.
			if (!this.Api)
				return;

			AscFonts.IsCheckSymbols             = false;
			//todo возможно стоит добавить проверку
			/*if(!this.pasteStart)
			{
				return;
			}*/
			this.pasteStart = false;
			this.specialPasteProps = null;
			this.bSaveFormat = false;
			//процесс специальной вставки заканчивается вместе с общей вставкой
			if(this.specialPasteStart)
			{
				this.Special_Paste_End();
				//TODO только для презентаций! проверить на остальных редакторах!
				if (this.isPasteOptions) {
					this.SpecialPasteButton_Show();
				} else if(!this.buttonInfo.isClean()){
					this.buttonInfo.asc_setOptions(null);
					this.Api.asc_ShowSpecialPasteButton(this.buttonInfo);
				}
			}
			else//если не было специальной вставки, необходимо показать кнопку специальной вставки
			{
				this.SpecialPasteButton_Show();
			}

			this.isPasteOptions = null;

			if(!checkEnd || (checkEnd && this.endRecalcDocument)) {
				this.doNotShowButton = false;
			}

			//TODO для excel заглушка. пересмотреть!
			if(this.bIsEndTransaction)
			{
				this.bIsEndTransaction = false;
				History.EndTransaction();
			}

			var _logicDoc = this.Api && this.Api.WordControl ? this.Api.WordControl.m_oLogicDocument : null;
			if (_logicDoc && _logicDoc.Action && _logicDoc.Action.Start && this.Api._finalizeAction) {
				this.Api._finalizeAction();
			}
		},
		
		SpecialPasteButton_Show : function()
		{
			if (!this.Api || this.doNotShowButton || !this.visiblePasteButton)
				return;

			//при быстром совместном редактировании отключаем возможность специальной вставки
			if(this.CheckFastCoEditing())
			{
				return;
			}

			var props = this.buttonInfo;
			if(props && props.options && props.options.length)
			{
				if((Asc["editor"] && Asc["editor"].wb) || props.cellCoord)
				{
					this.showSpecialPasteButton = true;
					this.Api.asc_ShowSpecialPasteButton(props);
				}
			}
		},


		SpecialPasteButtonById_Show: function()
		{
			if(!this.pasteStart) {
				this.endRecalcDocument = true;
			}

			if(!this.showButtonIdParagraph || this.pasteStart) {
				return;
			}

			if(!this.Api || !this.Api.asc_specialPasteShowButton || this.doNotShowButton || !this.visiblePasteButton)
			{
				if(this.doNotShowButton) {
					this.showButtonIdParagraph = null;
				}
				this.doNotShowButton = false;
				return;
			}

			if(this.Api.asc_specialPasteShowButton())
			{
				this.showSpecialPasteButton = true;
			}
		},

		SpecialPasteButton_Hide : function(needClean)
		{
			if (!this.Api)
				return;

			if(this.showSpecialPasteButton)
			{
				this.showSpecialPasteButton = false;
				this.CleanButtonInfo();
				this.Api.asc_HideSpecialPasteButton();
			} else if(needClean) {
				this.CleanButtonInfo();
			}
		},
		
		SpecialPasteButton_Update_Position : function()
		{
			if (!this.Api || !this.buttonInfo || this.buttonInfo.isClean())
				return;
			
			if(this.showSpecialPasteButton && !this.pasteStart)
			{
				this.Api.asc_UpdateSpecialPasteButton();
			}
		},

		CheckFastCoEditing: function()
		{
			if (!this.Api)
				return false;

			var res = false;

			var bFast = false;
			var bIsSingleUser = false;
			if(this.Api.collaborativeEditing)
			{
				bFast = this.Api.collaborativeEditing.m_bFast;
				bIsSingleUser = !this.Api.collaborativeEditing.getCollaborativeEditing();
			}
			else
			{
				bFast = AscCommon.CollaborativeEditing.m_bFast;
				bIsSingleUser = AscCommon.CollaborativeEditing.Is_SingleUser();
			}

			if(bFast && !bIsSingleUser)
			{
				res = true;
			}

			return res;
		},

		CleanButtonInfo: function()
		{
			this.buttonInfo.clean();
		},

		GetPastedData: function(bText) {
			if(bText && this.specialPasteData.text_data) {
				return this.specialPasteData.text_data;
			}
			return this.specialPasteData.data1;
		},

		setVisiblePasteButton: function(val)
		{
			this.visiblePasteButton = val;
			if (!val) {
				this.SpecialPasteButton_Hide();
			}
		},

		executeWithoutHideButton: function (runFunction) {
			var oldMode = this.showSpecialPasteButton;
			this.showSpecialPasteButton = false;
			runFunction();
			this.showSpecialPasteButton = oldMode;
		}
	};

	var g_clipboardBase = new CClipboardBase();
	window['AscCommon'] = window['AscCommon'] || {};
	window['AscCommon'].g_clipboardBase = g_clipboardBase;

	window['AscCommon'].specialPasteElemHeight = specialPasteElemHeight;
	window['AscCommon'].specialPasteElemWidth = specialPasteElemWidth;

	var g_specialPasteHelper = new CSpecialPasteHelper();
	window['AscCommon'].g_specialPasteHelper = g_specialPasteHelper;
})(window);

// copy/paste focus error!!!
window["asc_desktop_copypaste"] = function(_api, _method)
{
	var bIsFocus = _api.asc_IsFocus();
	if (!bIsFocus)
		_api.asc_enableKeyEvents(true);
	window["AscDesktopEditor"][_method]();
};
