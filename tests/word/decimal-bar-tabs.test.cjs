// SPDX-License-Identifier: AGPL-3.0-only
// SPDX-FileCopyrightText: Euro-Office contributors
'use strict';
// #204: decimal and bar tab stops.
// Run: node --test tests/word/decimal-bar-tabs.test.cjs
const {test} = require('node:test'), assert = require('node:assert/strict'), fs = require('node:fs'),
	path = require('node:path'), vm = require('node:vm');
const root = path.resolve(__dirname, '../..');
const read = file => fs.readFileSync(path.join(root, file), 'utf8');
const recalc = read('word/Editor/Paragraph_Recalculate.js');
const run = read('word/Editor/Run.js');
const paragraph = read('word/Editor/Paragraph.js');

function slice(text, from, to) {
	const a = text.indexOf(from);
	assert(a >= 0, from);
	const b = text.indexOf(to, a);
	assert(b > a, to);
	return text.slice(a, b + to.length);
}

function loadLastTab() {
	const ctx = vm.createContext({
		AscCommon: {MMToTwips: mm => mm * 20, document_compatibility_mode_Current: 16},
		tab_Left: 8, tab_Right: 7, tab_Center: 1, tab_Decimal: 3
	});
	ctx.ParaRun = function() {};
	vm.runInContext(slice(run, 'ParaRun.prototype.private_RecalculateLastTab = function', '\n};\n'), ctx);
	return ctx;
}

function makeLastTab(value, tabPos, x, textWidth, separatorWidth) {
	return {
		Value: value,
		TabPos: tabPos,
		X: 0,
		Item: {Width: 0, WidthVisible: 0},
		PageXLimit: 10000,
		DecimalTextWidth: textWidth,
		DecimalSeparatorWidth: separatorWidth,
		Reset: function() {}
	};
}

test('decimal tab aligns the separator at the stop', () => {
	const ctx = loadLastTab();
	const tab = makeLastTab(ctx.tab_Decimal, 50, 0, 10, 4);
	const x = ctx.ParaRun.prototype.private_RecalculateLastTab(tab, 10, 10000, false, 0, 0);
	assert.equal(tab.Item.Width, 46);
	assert.equal(x, 56);
});

test('decimal tab without a separator behaves like a right tab', () => {
	const ctx = loadLastTab();
	const tab = makeLastTab(ctx.tab_Decimal, 50, 0, 10, -1);
	const x = ctx.ParaRun.prototype.private_RecalculateLastTab(tab, 10, 10000, false, 0, 0);
	assert.equal(tab.Item.Width, 40);
	assert.equal(x, 50);
});

test('decimal tab does not move text back when there is no room on the left', () => {
	const ctx = loadLastTab();
	const tab = makeLastTab(ctx.tab_Decimal, 50, 0, 60, 60);
	const x = ctx.ParaRun.prototype.private_RecalculateLastTab(tab, 60, 10000, false, 0, 0);
	assert.equal(tab.Item.Width, 0);
	assert.equal(x, 60);
});

function loadGetTabPos() {
	const ctx = vm.createContext({
		AscCommon: {MMToTwips: mm => mm * 20},
		AscCommonWord: {Default_Tab_Stop: 12.7},
		tab_Left: 8, tab_Right: 7, tab_Center: 1, tab_Clear: 2, tab_Decimal: 3, tab_Num: 5, tab_Bar: 0
	});
	ctx.CParaTab = function(value, pos, leader) {
		this.Value = value;
		this.Pos = pos;
		this.Leader = leader || 0;
	};
	vm.runInContext('function Paragraph() {}\n' + slice(recalc, 'Paragraph.prototype.private_RecalculateGetTabPos = function', '\n};\n'), ctx);
	return ctx;
}

test('bar tabs are skipped and num tabs behave like left tabs', () => {
	const ctx = loadGetTabPos();
	const para = Object.create(ctx.Paragraph.prototype);
	para.GetPageContentFrame = () => ({X: 0, XLimit: 100});
	para.Get_FramePr = () => null;
	para.isRtlDirection = () => false;
	para.Lines = [{Ranges: [{X0: 0, X1: 0, XEnd: 100}]}];
	const prs = {RangesCount: 1, Ranges: [{X0: 0, X1: 0, XEnd: 100}], Line: 0, Range: 0};
	const paraPr = {Tabs: {GetCount: () => 2, Get: i => [{Value: ctx.tab_Bar, Pos: 20, Leader: 0}, {Value: ctx.tab_Decimal, Pos: 50, Leader: 0}][i]}, Ind: {Left: 0, Right: 0}, DefaultTab: 12.7};

	let pos = para.private_RecalculateGetTabPos(prs, 10, paraPr, 0, false);
	assert.equal(pos.TabValue, ctx.tab_Decimal);
	assert.equal(pos.TabWidth, 40);

	paraPr.Tabs.Get = i => ({Value: ctx.tab_Num, Pos: 20, Leader: 0});
	pos = para.private_RecalculateGetTabPos(prs, 10, paraPr, 0, false);
	assert.equal(pos.TabValue, ctx.tab_Left);
	assert.equal(pos.TabWidth, 10);
});

function loadDrawBarTabs() {
	const ctx = vm.createContext({
		g_dKoef_pt_to_mm: 25.4 / 72,
		tab_Bar: 0,
		c_oAscLineDrawingRule: {Left: 0}
	});
	vm.runInContext('function Paragraph() {}\n' + slice(paragraph, 'Paragraph.prototype.private_DrawBarTabs = function', '\n};\n'), ctx);
	return ctx;
}

test('bar tabs draw a vertical line at the stop', () => {
	const ctx = loadDrawBarTabs();
	const calls = [];
	const para = Object.create(ctx.Paragraph.prototype);
	para.Content = [{Get_CompiledPr: () => ({Color: {r: 17, g: 34, b: 51}})}];
	para.Pages = [{Y: 10, X: 20}];
	para.Lines = [{Y: 5, Metrics: {Ascent: 3, Descent: 2}}];
	para.private_DrawBarTabs(0, 0, {p_color: () => {}, drawVerLine: (...args) => calls.push(args)}, {
		getParagraphCompiledPr: () => ({ParaPr: {Tabs: {GetCount: () => 1, Get: () => ({Value: ctx.tab_Bar, Pos: 30})}}})
	});
	assert.equal(calls.length, 1);
	assert.equal(calls[0][1], 50);
	assert.ok(Math.abs(calls[0][4] - 0.75 * 25.4 / 72) < 1e-9);
});
