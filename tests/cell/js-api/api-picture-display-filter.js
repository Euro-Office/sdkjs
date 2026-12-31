/*
 * SPDX-FileCopyrightText: Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

(function (window)
{
	QUnit.module("PictureDisplayFilter", {
		beforeEach: function ()
		{
			this.api = AscTest.Editor;
			// The test environment stubs WorkbookView._init, so the canvases are not created
			this.wb = this.api.wb;
			this.shapeCtx = this.api.wb.shapeCtx;
			this.shapeOverlayCtx = this.api.wb.shapeOverlayCtx;
			this.api.wb.shapeCtx = new AscCommon.CGraphics();
			this.api.wb.shapeOverlayCtx = new AscCommon.CGraphics();
			this.redraws = 0;
			this.originalRedraw = this.api._onShowDrawingObjects;
			this.api._onShowDrawingObjects = function () { this.redraws++; }.bind(this);
			this.api.asc_setPictureDisplayFilter("");
			this.redraws = 0;
		},
		afterEach: function ()
		{
			this.api._onShowDrawingObjects = this.originalRedraw;
			this.api.wb = this.wb;
			this.api.asc_setPictureDisplayFilter("");
			this.api.wb.shapeCtx = this.shapeCtx;
			this.api.wb.shapeOverlayCtx = this.shapeOverlayCtx;
		}
	});

	QUnit.test("A valid filter is applied to the drawing objects canvas", function (assert) {
		assert.strictEqual(this.api.asc_setPictureDisplayFilter("grayscale(1)"), true, "A valid value is accepted");
		assert.strictEqual(this.api.pictureDisplayFilter, "grayscale(1)", "The api keeps the value");
		assert.strictEqual(this.api.wb.shapeCtx.pictureFilter, "grayscale(1)", "The drawing objects canvas gets the value");
		assert.strictEqual(this.api.wb.shapeOverlayCtx.pictureFilter, "", "The overlay canvas is not filtered");
		assert.strictEqual(this.redraws, 1, "The drawing objects are redrawn");
	});

	QUnit.test("An empty value or none turns the filter off", function (assert) {
		this.api.asc_setPictureDisplayFilter("grayscale(1)");

		assert.strictEqual(this.api.asc_setPictureDisplayFilter(""), true, "An empty string is accepted");
		assert.strictEqual(this.api.wb.shapeCtx.pictureFilter, "", "The filter is off");

		this.api.asc_setPictureDisplayFilter("grayscale(1)");
		assert.strictEqual(this.api.asc_setPictureDisplayFilter("none"), true, "none is accepted");
		assert.strictEqual(this.api.pictureDisplayFilter, "", "none is stored as an empty string");
		assert.strictEqual(this.api.wb.shapeCtx.pictureFilter, "", "The filter is off");
	});

	QUnit.test("A rejected value returns false and keeps the current filter", function (assert) {
		this.api.asc_setPictureDisplayFilter("grayscale(1)");
		this.redraws = 0;

		assert.strictEqual(this.api.asc_setPictureDisplayFilter("not a filter"), false, "An invalid value is refused");
		assert.strictEqual(this.api.pictureDisplayFilter, "grayscale(1)", "The api keeps the previous value");
		assert.strictEqual(this.api.wb.shapeCtx.pictureFilter, "grayscale(1)", "The canvas keeps the previous value");
		assert.strictEqual(this.redraws, 0, "No redraw");
	});

	QUnit.test("The drawing objects are redrawn only when the value changes", function (assert) {
		this.api.asc_setPictureDisplayFilter("grayscale(1)");
		assert.strictEqual(this.redraws, 1, "First call redraws");

		this.api.asc_setPictureDisplayFilter("grayscale(1)");
		assert.strictEqual(this.redraws, 1, "The same value does not redraw");

		this.api.asc_setPictureDisplayFilter("invert(1)");
		assert.strictEqual(this.redraws, 2, "A different value redraws");

		this.api.asc_setPictureDisplayFilter("none");
		assert.strictEqual(this.redraws, 3, "Turning off redraws");

		this.api.asc_setPictureDisplayFilter("");
		assert.strictEqual(this.redraws, 3, "Turning off twice does not redraw");
	});

	QUnit.test("The value is kept when the workbook view does not exist yet", function (assert) {
		this.api.wb = null;

		assert.strictEqual(this.api.asc_setPictureDisplayFilter("grayscale(1)"), true, "Accepted without a workbook view");
		assert.strictEqual(this.api.pictureDisplayFilter, "grayscale(1)", "The api keeps the value for the workbook view");
		assert.strictEqual(this.redraws, 0, "Nothing to redraw");
	});

	QUnit.test("A browser without canvas filter support returns false", function (assert) {
		const getContext = HTMLCanvasElement.prototype.getContext;
		HTMLCanvasElement.prototype.getContext = function () { return {}; };

		try
		{
			assert.strictEqual(this.api.asc_setPictureDisplayFilter("grayscale(1)"), false, "Not supported");
		}
		finally
		{
			HTMLCanvasElement.prototype.getContext = getContext;
		}
		assert.strictEqual(this.api.pictureDisplayFilter, "", "The api value is unchanged");
	});

})(window);
