/*
 * SPDX-FileCopyrightText: Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

$(function ()
{
	QUnit.module("PDF plugin methods");

	QUnit.test("GoToPage", function (assert)
	{
		const oldEditor = Asc.editor;
		const oldGetById = AscCommon.g_oTableId.GetById;
		let state;
		const page = {W : 600, H : 800, Dpi : 96};
		const pageInfo = {GetId : function () {return "page";}, GetIndex : function () {return 1;}};
		const viewer = {
			zoom          : 1,
			width         : 600,
			canvas        : {width : 600, height : 400},
			scrollX       : 0,
			scrollY       : 0,
			scrollWidth   : 14,
			drawingPages  : [page, page],
			file          : {pages : [page, page]},
			setZoom       : function (zoom) {state.zoom = zoom; this.zoom = zoom;},
			scrollToXY    : function (y, x) {state.pos = [x, y];},
			paint         : function () {}
		};
		const transform = {invert : {TransformPoint : function (x, y) {return {x : x, y : y};}}};
		const doc = {
			Viewer          : viewer,
			pagesTransform  : [transform, transform],
			GetPageInfo     : function (index) {return [pageInfo, pageInfo][index];},
			GetActionsQueue : function () {return {};}
		};
		const api = {getPDFDoc : function () {return doc;}, getDocumentRenderer : function () {return viewer;}};
		Asc.editor = window.editor = api;
		AscCommon.g_oTableId.GetById = function () {return pageInfo;};

		function goTo()
		{
			state = {zoom : null, pos : null};
			viewer.zoom = 1;
			const args = arguments;
			return [AscCommon.PDFEditorApi.prototype["pluginMethod_GoToPage"].apply(api, args), state.zoom, state.pos];
		}

		assert.deepEqual(goTo(1), [true, null, [0, 0]], "only a page");
		assert.deepEqual(goTo(1, null), [true, null, [0, 0]], "null as from a plugin");
		assert.deepEqual(goTo(1, [10, 20]), [true, null, [10, 20]], "a point");
		assert.deepEqual(goTo(1, [0, 0, 300, 200]), [true, 2, [0, 0]], "a rectangle");

		[-1, 2, 0.5, NaN, null, undefined, "x"].forEach(function (index)
		{
			assert.deepEqual(goTo(index, [0, 0]), [false, null, null], "page " + index);
		});
		["1", 5, {}, [NaN, 0], [null, 0], ["1", 0], [0, Infinity], [10, 10, 10, 10], [20, 0, 10, 10], [0, 0, NaN, 10]].forEach(function (rect)
		{
			assert.deepEqual(goTo(1, rect), [false, null, null], "rect " + JSON.stringify(rect));
		});

		AscCommon.g_oTableId.GetById = oldGetById;
		Asc.editor = window.editor = oldEditor;
	});
});
