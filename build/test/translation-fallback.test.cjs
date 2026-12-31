/**
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const source = fs.readFileSync(path.join(__dirname, '../../common/editorscommon.js'), 'utf8');
const context = vm.createContext({
    document: {},
    window: {
        Asc: {},
        AscCommon: {
            AscBrowser: {},
            c_oAscLockTypes: {kLockTypeNone: 0, kLockTypeMine: 1, kLockTypeOther: 2, kLockTypeOther2: 3, kLockTypeOther3: 4},
            c_oAscCustomShortcutType: {Symbol: 0},
            CColor: function() {},
            g_oCellAddressUtils: {},
            contentchanges_Add: function() {},
        },
    },
});
context.Asc = context.window.Asc;
context.AscCommon = context.window.AscCommon;
vm.runInContext(source, context);
const manager = context.window.AscCommon.translateManager;
manager.init({
    empty: '',
    number: 42,
    boolean: false,
    null: null,
    undefined: undefined,
    valid: 'translated',
});

test('translation fallback returns the key for empty and non-string values', () => {
    assert.equal(manager.getValue('empty'), 'empty');
    assert.equal(manager.getValue('number'), 'number');
    assert.equal(manager.getValue('boolean'), 'boolean');
    assert.equal(manager.getValue('null'), 'null');
    assert.equal(manager.getValue('undefined'), 'undefined');
    assert.equal(manager.getValue('missing'), 'missing');
});

test('translation fallback keeps non-empty string values', () => {
    assert.equal(manager.getValue('valid'), 'translated');
});
