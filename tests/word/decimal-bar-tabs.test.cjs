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
	vm.runInContext(slice(run, 'ParaRun.prototype.private_GetRecalculateTabWidth = function', '\n};\n'), ctx);
	vm.runInContext(slice(run, 'ParaRun.prototype.private_RecalculateLastTab = function', '\n};\n'), ctx);
	return ctx;
}

function loadDecimalTab() {
	const ctx = vm.createContext({
		para_Text: 1, para_FootnoteReference: 2, tab_Decimal: 3
	});
	ctx.ParaRun = function() {};
	vm.runInContext(slice(run, 'ParaRun.prototype.private_GetDecimalNumberText = function', '\n};\n'), ctx);
	vm.runInContext(slice(run, 'ParaRun.prototype.private_UpdateDecimalTab = function', '\n};\n'), ctx);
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

test('decimal tab state ignores footnote references without text methods', () => {
	const ctx = loadDecimalTab();
	const paraRun = Object.create(ctx.ParaRun.prototype);
	paraRun.Content = [];
	paraRun.private_UpdateDecimalTab(
		{LastTab: {Value: ctx.tab_Decimal, X: 0, DecimalSeparatorWidth: -1}},
		ctx.para_FootnoteReference,
		{},
		0,
		0,
		0
	);
});

test('decimal tab falls back to a right tab at the page limit', () => {
	const ctx = loadLastTab();
	const tab = makeLastTab(ctx.tab_Decimal, 100, 0, 10, 0);
	tab.PageXLimit = 80;
	const x = ctx.ParaRun.prototype.private_RecalculateLastTab(tab, 0, 80, true, 50, 0);
	assert.equal(tab.Item.Width, 30);
	assert.equal(x, 30);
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

test('decimal tab uses the last separator and measures spaces', () => {
	const ctx = loadDecimalTab();
	const paraRun = Object.create(ctx.ParaRun.prototype);
	const lastTab = {Value: ctx.tab_Decimal, X: 0, DecimalSeparatorWidth: -1};
	const items = Array.from('1,234.56', char => ({Type: ctx.para_Text, GetCharCode: () => char.charCodeAt(0)}));
	paraRun.Content = items;
	paraRun.GetParent = () => null;
	paraRun.GetPosInParent = () => -1;

	items.forEach((item, pos) => {
		paraRun.private_UpdateDecimalTab({LastTab: lastTab}, ctx.para_Text, item, pos, 0, 0, pos);
	});
	assert.equal(lastTab.DecimalSeparatorWidth, 5);

	lastTab.DecimalSeparatorWidth = -1;
	paraRun.Content = Array.from('12.50', char => ({Type: ctx.para_Text, GetCharCode: () => char.charCodeAt(0)}));
	paraRun.private_UpdateDecimalTab({LastTab: lastTab}, ctx.para_Text, paraRun.Content[2], 2, 0, 5, 2);
	assert.equal(lastTab.DecimalSeparatorWidth, 7);
});

test('decimal tab looks ahead into the next run', () => {
	const ctx = loadDecimalTab();
	const first = Object.create(ctx.ParaRun.prototype);
	const second = Object.create(ctx.ParaRun.prototype);
	const parent = {Content: [first, second]};
	first.Content = [{Type: ctx.para_Text, GetCharCode: () => '.'.charCodeAt(0)}];
	second.Content = [{Type: ctx.para_Text, GetCharCode: () => '5'.charCodeAt(0)}];
	first.GetParent = () => parent;
	first.GetPosInParent = () => 0;
	second.GetParent = () => null;
	second.GetPosInParent = () => -1;
	const lastTab = {Value: ctx.tab_Decimal, X: 0, DecimalSeparatorWidth: -1};

	first.private_UpdateDecimalTab({LastTab: lastTab}, ctx.para_Text, first.Content[0], 0, 0, 0, 2);
	assert.equal(lastTab.DecimalSeparatorWidth, 2);
});

test('decimal tab keeps the first number separator', () => {
	const ctx = loadDecimalTab();
	const paraRun = Object.create(ctx.ParaRun.prototype);
	const lastTab = {Value: ctx.tab_Decimal, X: 0, DecimalSeparatorWidth: -1};
	const text = '12.50 and 3.40';
	paraRun.Content = Array.from(text, char => ({Type: ctx.para_Text, GetCharCode: () => char.charCodeAt(0)}));
	paraRun.GetParent = () => null;
	paraRun.GetPosInParent = () => -1;

	paraRun.private_UpdateDecimalTab({LastTab: lastTab}, ctx.para_Text, paraRun.Content[2], 2, 0, 0, 2);
	assert.equal(lastTab.DecimalSeparatorWidth, 2);

	paraRun.private_UpdateDecimalTab({LastTab: lastTab}, ctx.para_Text, paraRun.Content[11], 11, 10, 0, 1);
	assert.equal(lastTab.DecimalSeparatorWidth, 2);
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
	vm.runInContext(slice(recalc, 'Paragraph.prototype.private_AddRecalculateTab = function', '\n};\n'), ctx);
	vm.runInContext(slice(recalc, 'Paragraph.prototype.private_GetRecalculateTabValue = function', '\n};\n'), ctx);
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
	para.Pages = [{Y: 10, X: 20, XLimit: 120}];
	para.Lines = [{Top: 2, Bottom: 7, Y: 5, Metrics: {Ascent: 3, Descent: 2}}];
	para.isRtlDirection = () => false;
	para.private_DrawBarTabs(0, 0, {p_color: () => {}, drawVerLine: (...args) => calls.push(args)}, {
		getParagraphCompiledPr: () => ({ParaPr: {Tabs: {GetCount: () => 1, Get: () => ({Value: ctx.tab_Bar, Pos: 30})}}})
	});
	assert.equal(calls.length, 1);
	assert.equal(calls[0][1], 50);
	assert.ok(Math.abs(calls[0][4] - 0.75 * 25.4 / 72) < 1e-9);
});

test('bar tabs use line bounds and RTL tab positions', () => {
	const ctx = loadDrawBarTabs();
	const calls = [];
	const para = Object.create(ctx.Paragraph.prototype);
	para.Content = [{Get_CompiledPr: () => ({Color: {r: 17, g: 34, b: 51}})}];
	para.Pages = [{Y: 10, X: 20, XLimit: 120}];
	para.Lines = [{Top: 4, Bottom: 9, Y: 5, Metrics: {Ascent: 3, Descent: 2}}];
	para.isRtlDirection = () => true;
	para.private_DrawBarTabs(0, 0, {p_color: () => {}, drawVerLine: (...args) => calls.push(args)}, {
		getParagraphCompiledPr: () => ({ParaPr: {Tabs: {GetCount: () => 1, Get: () => ({Value: ctx.tab_Bar, Pos: 30})}}})
	});
	assert.equal(calls.length, 1);
	assert.equal(calls[0][1], 90);
	assert.equal(calls[0][2], 14);
	assert.equal(calls[0][3], 19);
});
