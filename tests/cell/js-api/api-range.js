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

$(function () {
	let ws = AscTest.JsApi.GetActiveSheet();

    const initializeTest = function (/*rangeAddress optional*/) {
        var r = ws.GetRange("A1:Z100");
        r.Clear();
    };

	AscTest.JsApi.AddDefName('super', 'Sheet1!$A$1:$F$4');
	AscTest.JsApi.AddDefName('negativeIndexColumn', 'Sheet1!$F$5:$I$14');
	AscTest.JsApi.AddDefName('negativeIndexRow', 'Sheet1!$F$8:$H$13');
	AscTest.JsApi.AddDefName('outOfRangeColumn', 'Sheet1!$H$5:$I$14');
	AscTest.JsApi.AddDefName('outOfRangeRow', 'Sheet1!$F$11:$H$13');

    QUnit.module("Test api range sort for all editors");

    QUnit.test("SetSort: single cell, header yes, orientation column, ascending order", function(assert) {
        ws.GetRange("A1").SetValue("Header");
        ws.GetRange("A1:A1").SetSort("A1", "xlAscending", null, null, null, null, "xlYes", "xlSortColumns");
        // Header should remain unchanged
        assert.strictEqual(ws.GetRange("A1").GetValue(), "Header", "Single cell header remains unchanged");
    });

    QUnit.test( "Multi-key sorting by A then C (A asc, C desc) with key2=null (row)", function (assert) {
        // Transposed data: each value set in a column, rows are keys
        // r1: (2,1,2,1,2,1)
        // r2: (b,d,a,c,z,a)
        // r3: (3,1,5,2,2,4)
        ws.GetRange("A1").SetValue("2"); ws.GetRange("A2").SetValue("b"); ws.GetRange("A3").SetValue("3");
        ws.GetRange("B1").SetValue("1"); ws.GetRange("B2").SetValue("d"); ws.GetRange("B3").SetValue("1");
        ws.GetRange("C1").SetValue("2"); ws.GetRange("C2").SetValue("a"); ws.GetRange("C3").SetValue("5");
        ws.GetRange("D1").SetValue("1"); ws.GetRange("D2").SetValue("c"); ws.GetRange("D3").SetValue("2");
        ws.GetRange("E1").SetValue("2"); ws.GetRange("E2").SetValue("z"); ws.GetRange("E3").SetValue("2");
        ws.GetRange("F1").SetValue("1"); ws.GetRange("F2").SetValue("a"); ws.GetRange("F3").SetValue("4");

        // Sort by row 1 ascending, skip key2 (null), then by row 3 descending
        ws.GetRange("A1:F3").SetSort("A1", "xlAscending", null, null, "A3", "xlDescending", "xlNo", "xlSortRows");

        // Expected order (row 1 asc, then row 3 desc; row 2 ignored as tie-breaker):
        // r1: (1,1,1,2,2,2)
        // r2: (a,c,d,a,b,z)
        // r3: (4,2,1,5,3,2)
        assert.strictEqual(ws.GetRange("A1").GetValue(), 1, "Row1 A1");
        assert.strictEqual(ws.GetRange("B1").GetValue(), 1, "Row1 B1");
        assert.strictEqual(ws.GetRange("C1").GetValue(), 1, "Row1 C1");
        assert.strictEqual(ws.GetRange("D1").GetValue(), 2, "Row1 D1");
        assert.strictEqual(ws.GetRange("E1").GetValue(), 2, "Row1 E1");
        assert.strictEqual(ws.GetRange("F1").GetValue(), 2, "Row1 F1");
        assert.strictEqual(ws.GetRange("A2").GetValue(), "a", "Row2 A1");
        assert.strictEqual(ws.GetRange("B2").GetValue(), "c", "Row2 B1");
        assert.strictEqual(ws.GetRange("C2").GetValue(), "d", "Row2 C1");
        assert.strictEqual(ws.GetRange("D2").GetValue(), "a", "Row2 D1");
        assert.strictEqual(ws.GetRange("E2").GetValue(), "b", "Row2 E1");
        assert.strictEqual(ws.GetRange("F2").GetValue(), "z", "Row2 F1");
        assert.strictEqual(ws.GetRange("A3").GetValue(), 4, "Row3 A1");
        assert.strictEqual(ws.GetRange("B3").GetValue(), 2, "Row3 B1");
        assert.strictEqual(ws.GetRange("C3").GetValue(), 1, "Row3 C1");
        assert.strictEqual(ws.GetRange("D3").GetValue(), 5, "Row3 D1");
        assert.strictEqual(ws.GetRange("E3").GetValue(), 3, "Row3 E1");
        assert.strictEqual(ws.GetRange("F3").GetValue(), 2, "Row3 F1");
    });

    QUnit.test("SetSort: handles empty cells (row)", function (assert) {
        ws.GetRange("A1").SetValue("");
        ws.GetRange("B1").SetValue("2");
        ws.GetRange("C1").SetValue("");
        ws.GetRange("D1").SetValue("1");
        ws.GetRange("A1:D1").SetSort("A1", "xlAscending", null, null, null, null, "xlNo", "xlSortRows");
        assert.strictEqual(ws.GetRange("A1").GetValue(), 1);
        assert.strictEqual(ws.GetRange("B1").GetValue(), 2);
        assert.strictEqual(ws.GetRange("C1").GetValue(), "");
        assert.strictEqual(ws.GetRange("D1").GetValue(), "");
    });

    QUnit.test("SetSort: handles duplicate values (row)", function (assert) {
        ws.GetRange("A1").SetValue("2");
        ws.GetRange("B1").SetValue("2");
        ws.GetRange("C1").SetValue("1");
        ws.GetRange("D1").SetValue("1");
        ws.GetRange("A1:D1").SetSort("A1", "xlAscending", null, null, null, null, "xlNo", "xlSortRows");
        assert.strictEqual(ws.GetRange("A1").GetValue(), 1);
        assert.strictEqual(ws.GetRange("B1").GetValue(), 1);
        assert.strictEqual(ws.GetRange("C1").GetValue(), 2);
        assert.strictEqual(ws.GetRange("D1").GetValue(), 2);
    });

    QUnit.test("SetSort: handles mixed types (row)", function (assert) {
        ws.GetRange("A1").SetValue("2");
        ws.GetRange("B1").SetValue("apple");
        ws.GetRange("C1").SetValue("1");
        ws.GetRange("D1").SetValue("banana");
        ws.GetRange("A1:D1").SetSort("A1", "xlAscending", null, null, null, null, "xlNo", "xlSortRows");
        // Numbers before strings
        assert.strictEqual(ws.GetRange("A1").GetValue(), 1);
        assert.strictEqual(ws.GetRange("B1").GetValue(), 2);
        assert.strictEqual(ws.GetRange("C1").GetValue(), "apple");
        assert.strictEqual(ws.GetRange("D1").GetValue(), "banana");
    });

    QUnit.test("SetSort: handles single column (row)", function (assert) {
        ws.GetRange("A1").SetValue("5");
        ws.GetRange("A1:A1").SetSort("A1", "xlDescending", null, null, null, null, "xlNo", "xlSortRows");
        assert.strictEqual(ws.GetRange("A1").GetValue(), 5);
    });

    QUnit.test("SetSort: handles all identical values (row)", function (assert) {
        ws.GetRange("A1").SetValue("x");
        ws.GetRange("B1").SetValue("x");
        ws.GetRange("C1").SetValue("x");
        ws.GetRange("D1").SetValue("x");
        ws.GetRange("A1:D1").SetSort("A1", "xlAscending", null, null, null, null, "xlNo", "xlSortRows");
        assert.strictEqual(ws.GetRange("A1").GetValue(), "x");
        assert.strictEqual(ws.GetRange("B1").GetValue(), "x");
        assert.strictEqual(ws.GetRange("C1").GetValue(), "x");
        assert.strictEqual(ws.GetRange("D1").GetValue(), "x");
    });

    QUnit.test("SetSort: non-existent key row", function (assert) {
        ws.GetRange("A1").SetValue("1");
        ws.GetRange("B1").SetValue("2");
        ws.GetRange("C1").SetValue("3");
        ws.GetRange("A1:C1").SetSort("A5", "xlAscending", null, null, null, null, "xlNo", "xlSortRows");
        // Should not crash, order unchanged
        assert.strictEqual(ws.GetRange("A1").GetValue(), 1);
        assert.strictEqual(ws.GetRange("B1").GetValue(), 2);
        assert.strictEqual(ws.GetRange("C1").GetValue(), 3);
    });

    QUnit.test("SetSort: with header column (row)", function (assert) {
        ws.GetRange("A1").SetValue("Header");
        ws.GetRange("B1").SetValue("3");
        ws.GetRange("C1").SetValue("1");
        ws.GetRange("D1").SetValue("2");
        ws.GetRange("A1:D1").SetSort("B1", "xlAscending", null, null, null, null, "xlYes", "xlSortRows");
        // Header should remain at left
        assert.strictEqual(ws.GetRange("A1").GetValue(), "Header");
        assert.strictEqual(ws.GetRange("B1").GetValue(), 1);
        assert.strictEqual(ws.GetRange("C1").GetValue(), 2);
        assert.strictEqual(ws.GetRange("D1").GetValue(), 3);
    });

    QUnit.test("SetSort: handles empty cells", function (assert) {
        ws.GetRange("A1").SetValue("");
        ws.GetRange("A2").SetValue("2");
        ws.GetRange("A3").SetValue("");
        ws.GetRange("A4").SetValue("1");
        ws.GetRange("A1:A4").SetSort("A1", "xlAscending", null, null, null, null, "xlNo", "xlSortColumns");
        assert.strictEqual(ws.GetRange("A1").GetValue(), 1);
        assert.strictEqual(ws.GetRange("A2").GetValue(), 2);
        assert.strictEqual(ws.GetRange("A3").GetValue(), "");
        assert.strictEqual(ws.GetRange("A4").GetValue(), "");
    });

    QUnit.test("SetSort: handles duplicate values", function (assert) {
        ws.GetRange("A1").SetValue("2");
        ws.GetRange("A2").SetValue("2");
        ws.GetRange("A3").SetValue("1");
        ws.GetRange("A4").SetValue("1");
        ws.GetRange("A1:A4").SetSort("A1", "xlAscending", null, null, null, null, "xlNo", "xlSortColumns");
        assert.strictEqual(ws.GetRange("A1").GetValue(), 1);
        assert.strictEqual(ws.GetRange("A2").GetValue(), 1);
        assert.strictEqual(ws.GetRange("A3").GetValue(), 2);
        assert.strictEqual(ws.GetRange("A4").GetValue(), 2);
    });

    QUnit.test("SetSort: handles mixed types", function (assert) {
        ws.GetRange("A1").SetValue("2");
        ws.GetRange("A2").SetValue("apple");
        ws.GetRange("A3").SetValue("1");
        ws.GetRange("A4").SetValue("banana");
        ws.GetRange("A1:A4").SetSort("A1", "xlAscending", null, null, null, null, "xlNo", "xlSortColumns");

        // Numbers before strings
        assert.strictEqual(ws.GetRange("A1").GetValue(), 1);
        assert.strictEqual(ws.GetRange("A2").GetValue(), 2);
        assert.strictEqual(ws.GetRange("A3").GetValue(), "apple");
        assert.strictEqual(ws.GetRange("A4").GetValue(), "banana");
    });

    QUnit.test("SetSort: handles single row", function (assert) {
        ws.GetRange("A1").SetValue("5");
        ws.GetRange("A1:A1").SetSort("A1", "xlDescending", null, null, null, null, "xlNo", "xlSortColumns");
        assert.strictEqual(ws.GetRange("A1").GetValue(), 5);
    });

    QUnit.test("SetSort: handles all identical values", function (assert) {
        ws.GetRange("A1").SetValue("x");
        ws.GetRange("A2").SetValue("x");
        ws.GetRange("A3").SetValue("x");
        ws.GetRange("A4").SetValue("x");
        ws.GetRange("A1:A4").SetSort("A1", "xlAscending", null, null, null, null, "xlNo", "xlSortColumns");
        assert.strictEqual(ws.GetRange("A1").GetValue(), "x");
        assert.strictEqual(ws.GetRange("A2").GetValue(), "x");
        assert.strictEqual(ws.GetRange("A3").GetValue(), "x");
        assert.strictEqual(ws.GetRange("A4").GetValue(), "x");
    });

    QUnit.test("SetSort: non-existent key column", function (assert) {
        ws.GetRange("A1").SetValue("1");
        ws.GetRange("A2").SetValue("2");
        ws.GetRange("A3").SetValue("3");
        ws.GetRange("A1:A3").SetSort("Z1", "xlAscending", null, null, null, null, "xlNo", "xlSortColumns");
        // Should not crash, order unchanged
        assert.strictEqual(ws.GetRange("A1").GetValue(), 1);
        assert.strictEqual(ws.GetRange("A2").GetValue(), 2);
        assert.strictEqual(ws.GetRange("A3").GetValue(), 3);
    });

    QUnit.test("SetSort: with header row", function (assert) {
        ws.GetRange("A1").SetValue("Header");
        ws.GetRange("A2").SetValue("3");
        ws.GetRange("A3").SetValue("1");
        ws.GetRange("A4").SetValue("2");
        ws.GetRange("A1:A4").SetSort("A2", "xlAscending", null, null, null, null, "xlYes", "xlSortColumns");
        // Header should remain at top
        assert.strictEqual(ws.GetRange("A1").GetValue(), "Header");
        assert.strictEqual(ws.GetRange("A2").GetValue(), 1);
        assert.strictEqual(ws.GetRange("A3").GetValue(), 2);
        assert.strictEqual(ws.GetRange("A4").GetValue(), 3);
    });

    QUnit.test("SetSort: orientation row (sort by row)", function (assert) {
        ws.GetRange("A1").SetValue("1");
        ws.GetRange("B1").SetValue("3");
        ws.GetRange("C1").SetValue("2");
        ws.GetRange("A1:C1").SetSort("A1", "xlAscending", null, null, null, null, "xlNo", "xlSortRows");
        assert.strictEqual(ws.GetRange("A1").GetValue(), 1);
        assert.strictEqual(ws.GetRange("B1").GetValue(), 2);
        assert.strictEqual(ws.GetRange("C1").GetValue(), 3);
    });

    QUnit.test("Test asc_sortRanges", function (assert) {
        ws.GetRange("A1").SetValue("1");
        ws.GetRange("A2").SetValue("2");
        ws.GetRange("A3").SetValue("3");
        ws.GetRange("A4").SetValue("4");
        ws.GetRange("B1").SetValue("4");
        ws.GetRange("B2").SetValue("3");
        ws.GetRange("B3").SetValue("2");
        ws.GetRange("B4").SetValue("1");
        ws.GetRange("C1").SetValue("3");
        ws.GetRange("C2").SetValue("4");
        ws.GetRange("C3").SetValue("1");
        ws.GetRange("C4").SetValue("2");
        // ApiRange
        ws.GetRange("A1:C4").SetSort("A1", "xlDescending", null, null, null, null, "xlNo", "xlSortColumns");
        assert.strictEqual(ws.GetRange("A1").GetValue(), 4, "Check A1");
        assert.strictEqual(ws.GetRange("A2").GetValue(), 3, "Check A2");
        assert.strictEqual(ws.GetRange("A3").GetValue(), 2, "Check A3");
        assert.strictEqual(ws.GetRange("A4").GetValue(), 1, "Check A4");
        assert.strictEqual(ws.GetRange("B1").GetValue(), 1, "Check B1");
        assert.strictEqual(ws.GetRange("B2").GetValue(), 2, "Check B2");
        assert.strictEqual(ws.GetRange("B3").GetValue(), 3, "Check B3");
        assert.strictEqual(ws.GetRange("B4").GetValue(), 4, "Check B4");
        assert.strictEqual(ws.GetRange("C1").GetValue(), 2, "Check C1");
        assert.strictEqual(ws.GetRange("C2").GetValue(), 1, "Check C2");
        assert.strictEqual(ws.GetRange("C3").GetValue(), 4, "Check C3");
        assert.strictEqual(ws.GetRange("C4").GetValue(), 3, "Check C4");
    });

    QUnit.test("One column range sorting (A1:A5) asc/desc", function (assert) {
        // Set up
        ws.GetRange("A1").SetValue("5");
        ws.GetRange("A2").SetValue("3");
        ws.GetRange("A3").SetValue("4");
        ws.GetRange("A4").SetValue("1");
        ws.GetRange("A5").SetValue("2");

        // Ascending by A
        ws.GetRange("A1:A5").SetSort("A1", "xlAscending", null, null, null, null, "xlNo", "xlSortColumns");
        assert.strictEqual(ws.GetRange("A1").GetValue(), 1, "Asc A1");
        assert.strictEqual(ws.GetRange("A2").GetValue(), 2, "Asc A2");
        assert.strictEqual(ws.GetRange("A3").GetValue(), 3, "Asc A3");
        assert.strictEqual(ws.GetRange("A4").GetValue(), 4, "Asc A4");
        assert.strictEqual(ws.GetRange("A5").GetValue(), 5, "Asc A5");

        // Descending by A (same range)
        ws.GetRange("A1:A5").SetSort("A1", "xlDescending", null, null, null, null, "xlNo", "xlSortColumns");

        assert.strictEqual(ws.GetRange("A1").GetValue(), 5, "Desc A1");
        assert.strictEqual(ws.GetRange("A2").GetValue(), 4, "Desc A2");
        assert.strictEqual(ws.GetRange("A3").GetValue(), 3, "Desc A3");
        assert.strictEqual(ws.GetRange("A4").GetValue(), 2, "Desc A4");
        assert.strictEqual(ws.GetRange("A5").GetValue(), 1, "Desc A5");

        // Ascending by A
        ws.GetRange("B1").SetSort("A1", "xlDescending", null, null, null, null, "xlNo", "xlSortColumns");

        assert.strictEqual(ws.GetRange("A1").GetValue(), 5, "Asc A1");
        assert.strictEqual(ws.GetRange("A2").GetValue(), 4, "Asc A2");
        assert.strictEqual(ws.GetRange("A3").GetValue(), 3, "Asc A3");
        assert.strictEqual(ws.GetRange("A4").GetValue(), 2, "Asc A4");
        assert.strictEqual(ws.GetRange("A5").GetValue(), 1, "Asc A5");
    });

    QUnit.test("Two-column range sorting by first key (A)", function (assert) {
        // Reset grid A1:B4
        // Rows: [A,B] -> mix ensures row movement is visible
        ws.GetRange("A1").SetValue("3");
        ws.GetRange("B1").SetValue("a");
        ws.GetRange("A2").SetValue("1");
        ws.GetRange("B2").SetValue("c");
        ws.GetRange("A3").SetValue("2");
        ws.GetRange("B3").SetValue("b");
        ws.GetRange("A4").SetValue("4");
        ws.GetRange("B4").SetValue("d");

        // Sort A1:B4 by column A ascending
        ws.GetRange("A1:B4").SetSort("A1", "xlAscending", null, null, null, null, "xlNo", "xlSortColumns");
        // Expect rows ordered by A: (1,c), (2,b), (3,a), (4,d)
        assert.strictEqual(ws.GetRange("A1").GetValue(), 1, "Row1 A");
        assert.strictEqual(ws.GetRange("B1").GetValue(), "c", "Row1 B");
        assert.strictEqual(ws.GetRange("A2").GetValue(), 2, "Row2 A");
        assert.strictEqual(ws.GetRange("B2").GetValue(), "b", "Row2 B");
        assert.strictEqual(ws.GetRange("A3").GetValue(), 3, "Row3 A");
        assert.strictEqual(ws.GetRange("B3").GetValue(), "a", "Row3 B");
        assert.strictEqual(ws.GetRange("A4").GetValue(), 4, "Row4 A");
        assert.strictEqual(ws.GetRange("B4").GetValue(), "d", "Row4 B");
    });

    // 3) Two-column range sorting on key = second column (B)
    QUnit.test("Two-column range sorting by second key (B)", function (assert) {
        // Reset grid A1:B4 (same data as prior test)
        ws.GetRange("A1").SetValue("3");
        ws.GetRange("B1").SetValue("a");
        ws.GetRange("A2").SetValue("1");
        ws.GetRange("B2").SetValue("c");
        ws.GetRange("A3").SetValue("2");
        ws.GetRange("B3").SetValue("b");
        ws.GetRange("A4").SetValue("4");
        ws.GetRange("B4").SetValue("d");

        // Sort A1:B4 by column B ascending (key 'B1')
        ws.GetRange("A1:B4").SetSort("B1", "xlAscending", null, null, null, null, "xlNo", "xlSortColumns");

        // Expect rows ordered by B: a,b,c,d with A moved accordingly -> (3,a),(2,b),(1,c),(4,d)
        assert.strictEqual(ws.GetRange("A1").GetValue(), 3, "Row1 A (a)");
        assert.strictEqual(ws.GetRange("B1").GetValue(), "a", "Row1 B (a)");
        assert.strictEqual(ws.GetRange("A2").GetValue(), 2, "Row2 A (b)");
        assert.strictEqual(ws.GetRange("B2").GetValue(), "b", "Row2 B (b)");
        assert.strictEqual(ws.GetRange("A3").GetValue(), 1, "Row3 A (c)");
        assert.strictEqual(ws.GetRange("B3").GetValue(), "c", "Row3 B (c)");
        assert.strictEqual(ws.GetRange("A4").GetValue(), 4, "Row4 A (d)");
        assert.strictEqual(ws.GetRange("B4").GetValue(), "d", "Row4 B (d)");
    });

    // 4) Sorting with "invalid" sort range should not sort anything
    // (Practical, side-effect-free definition: a single-cell range is not sortable)
    QUnit.test("Invalid sort range (single cell) is a no-op", function (assert) {
        ws.GetRange("A1").SetValue("42");
        // Sorting a single cell can't reorder anything
        ws.GetRange("A1:A1").SetSort("A1", "xlAscending", null, null, null, null, "xlNo", "xlSortColumns");
        assert.strictEqual(ws.GetRange("A1").GetValue(), 42, "Single cell remains unchanged");
    });

    // 5) Sorting works only when sorting key and range intersect
    QUnit.test( "No sort when key does not intersect sort range", function (assert) {
        // Prepare A1:B4 data that would visibly change if any sort occurred
        ws.GetRange("A1").SetValue("5");
        ws.GetRange("B1").SetValue("w");
        ws.GetRange("A2").SetValue("3");
        ws.GetRange("B2").SetValue("y");
        ws.GetRange("A3").SetValue("4");
        ws.GetRange("B3").SetValue("x");
        ws.GetRange("A4").SetValue("1");
        ws.GetRange("B4").SetValue("z");

        // Place an unrelated key in column C so it does NOT intersect A1:B4
        ws.GetRange("C1").SetValue("10");
        ws.GetRange("C2").SetValue("20");
        ws.GetRange("C3").SetValue("30");
        ws.GetRange("C4").SetValue("40");

        // Attempt to sort A1:B4 using key at C1 (non-intersecting)
        ws.GetRange("A1:B4").SetSort("C1", "xlAscending", null, null, null, null, "xlNo", "xlSortColumns");

        // Expect NO changes in A/B
        assert.strictEqual(ws.GetRange("A1").GetValue(), 5, "A1 unchanged");
        assert.strictEqual(ws.GetRange("B1").GetValue(), "w", "B1 unchanged");
        assert.strictEqual(ws.GetRange("A2").GetValue(), 3, "A2 unchanged");
        assert.strictEqual(ws.GetRange("B2").GetValue(), "y", "B2 unchanged");
        assert.strictEqual(ws.GetRange("A3").GetValue(), 4, "A3 unchanged");
        assert.strictEqual(ws.GetRange("B3").GetValue(), "x", "B3 unchanged");
        assert.strictEqual(ws.GetRange("A4").GetValue(), 1, "A4 unchanged");
        assert.strictEqual(ws.GetRange("B4").GetValue(), "z", "B4 unchanged");
    });

    QUnit.test("Multi-key sorting by A then B (A asc, B desc)", function (assert) {
        // Data with duplicates in A so B can break ties
        // Original rows: (A,B)
        // 1: (2,b)
        // 2: (1,d)
        // 3: (2,a)
        // 4: (1,c)
        // 5: (3,e)
        ws.GetRange("A1").SetValue("2");
        ws.GetRange("B1").SetValue("b");
        ws.GetRange("A2").SetValue("1");
        ws.GetRange("B2").SetValue("d");
        ws.GetRange("A3").SetValue("2");
        ws.GetRange("B3").SetValue("a");
        ws.GetRange("A4").SetValue("1");
        ws.GetRange("B4").SetValue("c");
        ws.GetRange("A5").SetValue("3");
        ws.GetRange("B5").SetValue("e");

        // Sort A1:B5 by A ascending, then B descending
        ws.GetRange("A1:B5").SetSort(
            "A1",
            "xlAscending",
            "B1",
            "xlDescending",
            null,
            null,
            "xlNo",
            "xlSortColumns"
        );

        // Expected: (1,d), (1,c), (2,b), (2,a), (3,e)
        assert.strictEqual(ws.GetRange("A1").GetValue(), 1, "Row1 A");
        assert.strictEqual(ws.GetRange("B1").GetValue(), "d", "Row1 B");
        assert.strictEqual(ws.GetRange("A2").GetValue(), 1, "Row2 A");
        assert.strictEqual(ws.GetRange("B2").GetValue(), "c", "Row2 B");
        assert.strictEqual(ws.GetRange("A3").GetValue(), 2, "Row3 A");
        assert.strictEqual(ws.GetRange("B3").GetValue(), "b", "Row3 B");
        assert.strictEqual(ws.GetRange("A4").GetValue(), 2, "Row4 A");
        assert.strictEqual(ws.GetRange("B4").GetValue(), "a", "Row4 B");
        assert.strictEqual(ws.GetRange("A5").GetValue(), 3, "Row5 A");
        assert.strictEqual(ws.GetRange("B5").GetValue(), "e", "Row5 B");
    });

    QUnit.test("Multi-key sorting by A then B then C (A asc, B asc, C desc)", function (assert) {
        // Initial data (A,B,C) with ties in A and B so C can break ties:
        // r1: (2,b,3)
        // r2: (1,d,1)
        // r3: (2,a,5)
        // r4: (1,c,2)
        // r5: (3,e,9)
        // r6: (2,a,1)
        // r7: (2,b,2)
        // r8: (1,c,1)
        ws.GetRange("A1").SetValue("2");
        ws.GetRange("B1").SetValue("b");
        ws.GetRange("C1").SetValue("3");
        ws.GetRange("A2").SetValue("1");
        ws.GetRange("B2").SetValue("d");
        ws.GetRange("C2").SetValue("1");
        ws.GetRange("A3").SetValue("2");
        ws.GetRange("B3").SetValue("a");
        ws.GetRange("C3").SetValue("5");
        ws.GetRange("A4").SetValue("1");
        ws.GetRange("B4").SetValue("c");
        ws.GetRange("C4").SetValue("2");
        ws.GetRange("A5").SetValue("3");
        ws.GetRange("B5").SetValue("e");
        ws.GetRange("C5").SetValue("9");
        ws.GetRange("A6").SetValue("2");
        ws.GetRange("B6").SetValue("a");
        ws.GetRange("C6").SetValue("1");
        ws.GetRange("A7").SetValue("2");
        ws.GetRange("B7").SetValue("b");
        ws.GetRange("C7").SetValue("2");
        ws.GetRange("A8").SetValue("1");
        ws.GetRange("B8").SetValue("c");
        ws.GetRange("C8").SetValue("1");

        // Sort by A asc, then B asc, then C desc
        ws.GetRange("A1:C8").SetSort("A1", "xlAscending", "B1", "xlAscending", "C1", "xlDescending", "xlNo", "xlSortColumns");

        // Expected order:
        // (1,c,2), (1,c,1), (1,d,1),
        // (2,a,5), (2,a,1), (2,b,3), (2,b,2),
        // (3,e,9)

        // Row 1
        assert.strictEqual(ws.GetRange("A1").GetValue(), 1, "R1 A");
        assert.strictEqual(ws.GetRange("B1").GetValue(), "c", "R1 B");
        assert.strictEqual(ws.GetRange("C1").GetValue(), 2, "R1 C");

        // Row 2
        assert.strictEqual(ws.GetRange("A2").GetValue(), 1, "R2 A");
        assert.strictEqual(ws.GetRange("B2").GetValue(), "c", "R2 B");
        assert.strictEqual(ws.GetRange("C2").GetValue(), 1, "R2 C");

        // Row 3
        assert.strictEqual(ws.GetRange("A3").GetValue(), 1, "R3 A");
        assert.strictEqual(ws.GetRange("B3").GetValue(), "d", "R3 B");
        assert.strictEqual(ws.GetRange("C3").GetValue(), 1, "R3 C");

        // Row 4
        assert.strictEqual(ws.GetRange("A4").GetValue(), 2, "R4 A");
        assert.strictEqual(ws.GetRange("B4").GetValue(), "a", "R4 B");
        assert.strictEqual(ws.GetRange("C4").GetValue(), 5, "R4 C");

        // Row 5
        assert.strictEqual(ws.GetRange("A5").GetValue(), 2, "R5 A");
        assert.strictEqual(ws.GetRange("B5").GetValue(), "a", "R5 B");
        assert.strictEqual(ws.GetRange("C5").GetValue(), 1, "R5 C");

        // Row 6
        assert.strictEqual(ws.GetRange("A6").GetValue(), 2, "R6 A");
        assert.strictEqual(ws.GetRange("B6").GetValue(), "b", "R6 B");
        assert.strictEqual(ws.GetRange("C6").GetValue(), 3, "R6 C");

        // Row 7
        assert.strictEqual(ws.GetRange("A7").GetValue(), 2, "R7 A");
        assert.strictEqual(ws.GetRange("B7").GetValue(), "b", "R7 B");
        assert.strictEqual(ws.GetRange("C7").GetValue(), 2, "R7 C");

        // Row 8
        assert.strictEqual(ws.GetRange("A8").GetValue(), 3, "R8 A");
        assert.strictEqual(ws.GetRange("B8").GetValue(), "e", "R8 B");
        assert.strictEqual(ws.GetRange("C8").GetValue(), 9, "R8 C");
    });

    QUnit.test("Multi-key sorting by A then C (A asc, C desc) with key2=null", function (assert) {
        // Initial data (A,B,C). B exists but must NOT be used as a tie-breaker.
        // r1: (2,b,3)
        // r2: (1,d,1)
        // r3: (2,a,5)
        // r4: (1,c,2)
        // r5: (2,z,2)
        // r6: (1,a,4)
        ws.GetRange("A1").SetValue("2");
        ws.GetRange("B1").SetValue("b");
        ws.GetRange("C1").SetValue("3");
        ws.GetRange("A2").SetValue("1");
        ws.GetRange("B2").SetValue("d");
        ws.GetRange("C2").SetValue("1");
        ws.GetRange("A3").SetValue("2");
        ws.GetRange("B3").SetValue("a");
        ws.GetRange("C3").SetValue("5");
        ws.GetRange("A4").SetValue("1");
        ws.GetRange("B4").SetValue("c");
        ws.GetRange("C4").SetValue("2");
        ws.GetRange("A5").SetValue("2");
        ws.GetRange("B5").SetValue("z");
        ws.GetRange("C5").SetValue("2");
        ws.GetRange("A6").SetValue("1");
        ws.GetRange("B6").SetValue("a");
        ws.GetRange("C6").SetValue("4");

        // Sort by A ascending, skip key2 (null), then by C descending.
        ws.GetRange("A1:C6").SetSort("A1", "xlAscending", null, null, "C1", "xlDescending", "xlNo", "xlSortColumns");

        // Expected order (A asc, then C desc; B ignored as a tie-breaker):
        // (1, a, 4), (1, c, 2), (1, d, 1), (2, a, 5), (2, b, 3), (2, z, 2)

        // Row 1
        assert.strictEqual(ws.GetRange("A1").GetValue(), 1, "R1 A");
        assert.strictEqual(ws.GetRange("B1").GetValue(), "a", "R1 B");
        assert.strictEqual(ws.GetRange("C1").GetValue(), 4, "R1 C");

        // Row 2
        assert.strictEqual(ws.GetRange("A2").GetValue(), 1, "R2 A");
        assert.strictEqual(ws.GetRange("B2").GetValue(), "c", "R2 B");
        assert.strictEqual(ws.GetRange("C2").GetValue(), 2, "R2 C");

        // Row 3
        assert.strictEqual(ws.GetRange("A3").GetValue(), 1, "R3 A");
        assert.strictEqual(ws.GetRange("B3").GetValue(), "d", "R3 B");
        assert.strictEqual(ws.GetRange("C3").GetValue(), 1, "R3 C");

        // Row 4
        assert.strictEqual(ws.GetRange("A4").GetValue(), 2, "R4 A");
        assert.strictEqual(ws.GetRange("B4").GetValue(), "a", "R4 B");
        assert.strictEqual(ws.GetRange("C4").GetValue(), 5, "R4 C");

        // Row 5
        assert.strictEqual(ws.GetRange("A5").GetValue(), 2, "R5 A");
        assert.strictEqual(ws.GetRange("B5").GetValue(), "b", "R5 B");
        assert.strictEqual(ws.GetRange("C5").GetValue(), 3, "R5 C");

        // Row 6
        assert.strictEqual(ws.GetRange("A6").GetValue(), 2, "R6 A");
        assert.strictEqual(ws.GetRange("B6").GetValue(), "z", "R6 B");
        assert.strictEqual(ws.GetRange("C6").GetValue(), 2, "R6 C");
    });

    QUnit.test("SetSort: A1:C4, sort by 'super' defined name, headers no, orientation column, should sort by A", function(assert) {
        // Fill A1:C4 with values:
        // 1 4 3
        // 2 3 4
        // 3 2 1
        // 4 1 2
        ws.GetRange("A1").SetValue("1"); ws.GetRange("B1").SetValue("4"); ws.GetRange("C1").SetValue("3");
        ws.GetRange("A2").SetValue("2"); ws.GetRange("B2").SetValue("3"); ws.GetRange("C2").SetValue("4");
        ws.GetRange("A3").SetValue("3"); ws.GetRange("B3").SetValue("2"); ws.GetRange("C3").SetValue("1");
        ws.GetRange("A4").SetValue("4"); ws.GetRange("B4").SetValue("1"); ws.GetRange("C4").SetValue("2");

        // Sort by key range C1:A1 (i.e., sort columns by row 1 descending)
        ws.GetRange("A1:C4").SetSort("super", "xlDescending", null, null, null, null, "xlNo", "xlSortColumns");

        // sort by A Column
        assert.strictEqual(ws.GetRange("A1").GetValue(), 4); assert.strictEqual(ws.GetRange("B1").GetValue(), 1); assert.strictEqual(ws.GetRange("C1").GetValue(), 2);
        assert.strictEqual(ws.GetRange("A2").GetValue(), 3); assert.strictEqual(ws.GetRange("B2").GetValue(), 2); assert.strictEqual(ws.GetRange("C2").GetValue(), 1);
        assert.strictEqual(ws.GetRange("A3").GetValue(), 2); assert.strictEqual(ws.GetRange("B3").GetValue(), 3); assert.strictEqual(ws.GetRange("C3").GetValue(), 4);
        assert.strictEqual(ws.GetRange("A4").GetValue(), 1); assert.strictEqual(ws.GetRange("B4").GetValue(), 4); assert.strictEqual(ws.GetRange("C4").GetValue(), 3);
    });

    QUnit.test("SetSort: negativeIndexColumn", function(assert) {
        ws.GetRange("F8").SetValue("1"); ws.GetRange('G8').SetValue("4"); ws.GetRange("H8").SetValue("3");
        ws.GetRange("F9").SetValue("2"); ws.GetRange('G9').SetValue("3"); ws.GetRange("H9").SetValue("4");
        ws.GetRange("F10").SetValue("3"); ws.GetRange('G10').SetValue("2"); ws.GetRange("H10").SetValue("1");
        ws.GetRange("F11").SetValue("4"); ws.GetRange('G11').SetValue("1"); ws.GetRange("H11").SetValue("2");

        ws.GetRange("G8:H11").SetSort("negativeIndexColumn", "xlDescending", null, null, null, null, "xlNo", "xlSortColumns");
        // should be no changes at all
        assert.strictEqual(ws.GetRange("F8").GetValue(), 1); assert.strictEqual(ws.GetRange('G8').GetValue(), 4); assert.strictEqual(ws.GetRange("H8").GetValue(), 3);
        assert.strictEqual(ws.GetRange("F9").GetValue(), 2); assert.strictEqual(ws.GetRange('G9').GetValue(), 3); assert.strictEqual(ws.GetRange("H9").GetValue(), 4);
        assert.strictEqual(ws.GetRange("F10").GetValue(), 3); assert.strictEqual(ws.GetRange('G10').GetValue(), 2); assert.strictEqual(ws.GetRange("H10").GetValue(), 1);
        assert.strictEqual(ws.GetRange("F11").GetValue(), 4); assert.strictEqual(ws.GetRange('G11').GetValue(), 1); assert.strictEqual(ws.GetRange("H11").GetValue(), 2);
    });

    QUnit.test("SetSort: negativeIndexRow", function(assert) {
        ws.GetRange("F8").SetValue("1"); ws.GetRange('G8').SetValue("4"); ws.GetRange("H8").SetValue("3");
        ws.GetRange("F9").SetValue("2"); ws.GetRange('G9').SetValue("3"); ws.GetRange("H9").SetValue("4");
        ws.GetRange("F10").SetValue("3"); ws.GetRange('G10').SetValue("2"); ws.GetRange("H10").SetValue("1");
        ws.GetRange("F11").SetValue("4"); ws.GetRange('G11').SetValue("1"); ws.GetRange("H11").SetValue("2");

        ws.GetRange("F9:H11").SetSort("negativeIndexRow", "xlDescending", null, null, null, null, "xlNo", "xlSortRows");
        // should be no changes at all
        assert.strictEqual(ws.GetRange("F8").GetValue(), 1); assert.strictEqual(ws.GetRange('G8').GetValue(), 4); assert.strictEqual(ws.GetRange("H8").GetValue(), 3);
        assert.strictEqual(ws.GetRange("F9").GetValue(), 2); assert.strictEqual(ws.GetRange('G9').GetValue(), 3); assert.strictEqual(ws.GetRange("H9").GetValue(), 4);
        assert.strictEqual(ws.GetRange("F10").GetValue(), 3); assert.strictEqual(ws.GetRange('G10').GetValue(), 2); assert.strictEqual(ws.GetRange("H10").GetValue(), 1);
        assert.strictEqual(ws.GetRange("F11").GetValue(), 4); assert.strictEqual(ws.GetRange('G11').GetValue(), 1); assert.strictEqual(ws.GetRange("H11").GetValue(), 2);
    });

    QUnit.test("SetSort: outOfRangeColumn", function(assert) {
        ws.GetRange("F8").SetValue("1"); ws.GetRange('G8').SetValue("4"); ws.GetRange("H8").SetValue("3");
        ws.GetRange("F9").SetValue("2"); ws.GetRange('G9').SetValue("3"); ws.GetRange("H9").SetValue("4");
        ws.GetRange("F10").SetValue("3"); ws.GetRange('G10').SetValue("2"); ws.GetRange("H10").SetValue("1");
        ws.GetRange("F11").SetValue("4"); ws.GetRange('G11').SetValue("1"); ws.GetRange("H11").SetValue("2");

        ws.GetRange("F8:G11").SetSort("outOfRangeColumn", "xlDescending", null, null, null, null, "xlNo", "xlSortColumns");
        // should be no changes at all
        assert.strictEqual(ws.GetRange("F8").GetValue(), 1); assert.strictEqual(ws.GetRange('G8').GetValue(), 4); assert.strictEqual(ws.GetRange("H8").GetValue(), 3);
        assert.strictEqual(ws.GetRange("F9").GetValue(), 2); assert.strictEqual(ws.GetRange('G9').GetValue(), 3); assert.strictEqual(ws.GetRange("H9").GetValue(), 4);
        assert.strictEqual(ws.GetRange("F10").GetValue(), 3); assert.strictEqual(ws.GetRange('G10').GetValue(), 2); assert.strictEqual(ws.GetRange("H10").GetValue(), 1);
        assert.strictEqual(ws.GetRange("F11").GetValue(), 4); assert.strictEqual(ws.GetRange('G11').GetValue(), 1); assert.strictEqual(ws.GetRange("H11").GetValue(), 2);
    });

    QUnit.test("SetSort: outOfRangeRow", function(assert) {
        ws.GetRange("F8").SetValue("1"); ws.GetRange('G8').SetValue("4"); ws.GetRange("H8").SetValue("3");
        ws.GetRange("F9").SetValue("2"); ws.GetRange('G9').SetValue("3"); ws.GetRange("H9").SetValue("4");
        ws.GetRange("F10").SetValue("3"); ws.GetRange('G10').SetValue("2"); ws.GetRange("H10").SetValue("1");
        ws.GetRange("F11").SetValue("4"); ws.GetRange('G11').SetValue("1"); ws.GetRange("H11").SetValue("2");

        ws.GetRange("F8:H10").SetSort("outOfRangeRow", "xlDescending", null, null, null, null, "xlNo", "xlSortRows");
        // should be no changes at all
        assert.strictEqual(ws.GetRange("F8").GetValue(), 1); assert.strictEqual(ws.GetRange('G8').GetValue(), 4); assert.strictEqual(ws.GetRange("H8").GetValue(), 3);
        assert.strictEqual(ws.GetRange("F9").GetValue(), 2); assert.strictEqual(ws.GetRange('G9').GetValue(), 3); assert.strictEqual(ws.GetRange("H9").GetValue(), 4);
        assert.strictEqual(ws.GetRange("F10").GetValue(), 3); assert.strictEqual(ws.GetRange('G10').GetValue(), 2); assert.strictEqual(ws.GetRange("H10").GetValue(), 1);
        assert.strictEqual(ws.GetRange("F11").GetValue(), 4); assert.strictEqual(ws.GetRange('G11').GetValue(), 1); assert.strictEqual(ws.GetRange("H11").GetValue(), 2);
    });

    QUnit.module("GetValue typed return values");

    QUnit.test("GetValue: single cell returns correct JS type", function (assert) {
        // integer number
        ws.GetRange("A1").SetValue("42");
        assert.strictEqual(ws.GetRange("A1").GetValue(), 42, "integer → number");
        assert.strictEqual(typeof ws.GetRange("A1").GetValue(), "number", "integer typeof number");

        // fractional number
        ws.GetRange("A2").SetValue("3.14");
        assert.strictEqual(ws.GetRange("A2").GetValue(), 3.14, "float → number");
        assert.strictEqual(typeof ws.GetRange("A2").GetValue(), "number", "float typeof number");

        // boolean true via formula
        ws.GetRange("A3").SetValue("=TRUE()");
        assert.strictEqual(ws.GetRange("A3").GetValue(), true, "TRUE() → boolean true");
        assert.strictEqual(typeof ws.GetRange("A3").GetValue(), "boolean", "TRUE() typeof boolean");

        // boolean false via formula
        ws.GetRange("A4").SetValue("=FALSE()");
        assert.strictEqual(ws.GetRange("A4").GetValue(), false, "FALSE() → boolean false");
        assert.strictEqual(typeof ws.GetRange("A4").GetValue(), "boolean", "FALSE() typeof boolean");

        // string
        ws.GetRange("A5").SetValue("hello");
        assert.strictEqual(ws.GetRange("A5").GetValue(), "hello", "text → string");
        assert.strictEqual(typeof ws.GetRange("A5").GetValue(), "string", "text typeof string");

        // empty cell
        ws.GetRange("A6").SetValue("");
        assert.strictEqual(ws.GetRange("A6").GetValue(), "", "empty → empty string");
    });

    QUnit.test("GetValue: multi-cell range returns 2D array with correct types", function (assert) {
        ws.GetRange("B1").SetValue("10");
        ws.GetRange("B2").SetValue("=TRUE()");
        ws.GetRange("B3").SetValue("text");

        var result = ws.GetRange("B1:B3").GetValue();

        assert.ok(Array.isArray(result), "result is array");
        assert.strictEqual(result[0][0], 10, "[0][0] integer");
        assert.strictEqual(result[1][0], true, "[1][0] boolean true");
        assert.strictEqual(result[2][0], "text", "[2][0] string");
    });

    QUnit.module("Test api range find for all editors");

    QUnit.test("Replace: replaces text in a range and leaves later searches unaffected", function (assert) {
        const done = assert.async();
        const sheet = ws;
        const address = function (found) {
            return found && found.GetAddress(true, true, "xlA1", false);
        };
        sheet.GetRange("AA201").SetValue("foo");
        sheet.GetRange("AB202").SetValue("foo");
        sheet.GetRange("AC203").SetValue("foo");
        sheet.GetRange("AD201").SetValue("baz");

        const range = sheet.GetRange("AA201:AB202");
        assert.strictEqual(range.Replace({What: "missing", Replacement: "x", ReplaceAll: true}), false, "Replace returns false when nothing matches");
        assert.strictEqual(range.Replace({What: "foo", Replacement: "bar", ReplaceAll: true}), true, "Replace returns true when a match is found");

        // the replace goes on in a timer, a Find in the same run must not see its matches
        const other = sheet.GetRange("AD201:AD203");
        assert.strictEqual(address(other.Find("zzz", "AD201", "xlValues", "xlWhole", "xlByRows", "xlNext", false)), null, "Find right after Replace returns null when nothing matches");
        assert.strictEqual(address(other.Find("baz", "AD201", "xlValues", "xlWhole", "xlByRows", "xlNext", false)), "$AD$201", "Find right after Replace finds its own match");

        let attempts = 0;
        const check = function () {
            if (sheet.GetRange("AB202").GetValue() !== "bar" && ++attempts < 100) {
                return setTimeout(check, 20);
            }
            assert.strictEqual(sheet.GetRange("AA201").GetValue(), "bar", "AA201 replaced");
            assert.strictEqual(sheet.GetRange("AB202").GetValue(), "bar", "AB202 replaced");
            assert.strictEqual(sheet.GetRange("AC203").GetValue(), "foo", "AC203 outside the range is untouched");
            assert.strictEqual(address(sheet.GetRange("AA201:AC203").Find("foo", "AA201", "xlValues", "xlWhole", "xlByRows", "xlNext", false)), "$AC$203", "Find after the replace sees only the remaining match");
            sheet.GetRange("AA201:AD203").Clear();
            done();
        };
        check();
    });

    QUnit.test("Find: finds first exact match by rows", function (assert) {
        initializeTest();
        ws.GetRange("A1").SetValue("100");
        ws.GetRange("B1").SetValue("200");
        ws.GetRange("C1").SetValue("300");
        ws.GetRange("A2").SetValue("200");
        ws.GetRange("B2").SetValue("400");
        ws.GetRange("C2").SetValue("200");

        const range = ws.GetRange("A1:C2");
        const found = range.Find("200", "A1", "xlValues", "xlWhole", "xlByRows", "xlNext", false);

        assert.ok(found, "Find returned a range");
        assert.strictEqual(found.GetAddress(true, true, "xlA1", false), "$B$1", "First match by rows is B1");
    });

    QUnit.test("Find: finds first exact match by columns", function (assert) {
        initializeTest();
        ws.GetRange("A1").SetValue("100");
        ws.GetRange("B1").SetValue("200");
        ws.GetRange("C1").SetValue("300");
        ws.GetRange("A2").SetValue("200");
        ws.GetRange("B2").SetValue("400");
        ws.GetRange("C2").SetValue("200");

        const range = ws.GetRange("A1:C2");
        const found = range.Find("200", "A1", "xlValues", "xlWhole", "xlByColumns", "xlNext", false);

        assert.ok(found, "Find returned a range");
        assert.strictEqual(found.GetAddress(true, true, "xlA1", false), "$A$2", "First match by columns is A2");
    });

    QUnit.test("Find: returns null when value does not exist", function (assert) {
        initializeTest();
        ws.GetRange("A1").SetValue("100");
        ws.GetRange("A2").SetValue("200");
        ws.GetRange("A3").SetValue("300");

        const range = ws.GetRange("A1:A3");
        const found = range.Find("999", "A1", "xlValues", "xlWhole", "xlByRows", "xlNext", false);

        assert.strictEqual(found, null, "Find returns null when nothing found");
    });

    QUnit.test("FindNext: iterates all matches by rows", function (assert) {
        initializeTest();
        ws.GetRange("A1").SetValue("200");
        ws.GetRange("B1").SetValue("x");
        ws.GetRange("C1").SetValue("200");
        ws.GetRange("A2").SetValue("y");
        ws.GetRange("B2").SetValue("200");
        ws.GetRange("C2").SetValue("z");

        const range = ws.GetRange("A1:C2");
        const first = range.Find("200", "A1", "xlValues", "xlWhole", "xlByRows", "xlNext", false);
        const second = range.FindNext(first);
        const third = range.FindNext(second);

        assert.ok(first, "First result exists");
        assert.ok(second, "Second result exists");
        assert.ok(third, "Third result exists");

        assert.strictEqual(first.GetAddress(true, true, "xlA1", false), "$C$1", "First match is C1");
        assert.strictEqual(second.GetAddress(true, true, "xlA1", false), "$B$2", "Second match is B2");
        assert.strictEqual(third.GetAddress(true, true, "xlA1", false), "$A$1", "Third match wrapped to A1");
    });

    QUnit.test("FindNext: iterates all matches by columns", function (assert) {
        initializeTest();
        ws.GetRange("A1").SetValue("200");
        ws.GetRange("B1").SetValue("x");
        ws.GetRange("C1").SetValue("200");
        ws.GetRange("A2").SetValue("y");
        ws.GetRange("B2").SetValue("200");
        ws.GetRange("C2").SetValue("z");

        const range = ws.GetRange("A1:C2");
        const first = range.Find("200", "A1", "xlValues", "xlWhole", "xlByColumns", "xlNext", false);
        const second = range.FindNext(first);
        const third = range.FindNext(second);

        assert.ok(first, "First result exists");
        assert.ok(second, "Second result exists");
        assert.ok(third, "Third result exists");

        assert.strictEqual(first.GetAddress(true, true, "xlA1", false), "$B$2", "First match is B2");
        assert.strictEqual(second.GetAddress(true, true, "xlA1", false), "$C$1", "Second match is C1");
        assert.strictEqual(third.GetAddress(true, true, "xlA1", false), "$A$1", "Third match wrapped to A1");
    });

    QUnit.test("FindPrevious: iterates backwards by rows", function (assert) {
        initializeTest();
        ws.GetRange("A1").SetValue("200");
        ws.GetRange("B1").SetValue("x");
        ws.GetRange("C1").SetValue("200");
        ws.GetRange("A2").SetValue("y");
        ws.GetRange("B2").SetValue("200");
        ws.GetRange("C2").SetValue("z");

        const range = ws.GetRange("A1:C2");
        const first = range.Find("200", "C2", "xlValues", "xlWhole", "xlByRows", "xlPrevious", false);
        const second = range.FindPrevious(first);
        const third = range.FindPrevious(second);

        assert.ok(first, "First result exists");
        assert.ok(second, "Second result exists");
        assert.ok(third, "Third result exists");

        assert.strictEqual(first.GetAddress(true, true, "xlA1", false), "$B$2", "First previous match is B2");
        assert.strictEqual(second.GetAddress(true, true, "xlA1", false), "$C$1", "Second previous match is C1");
        assert.strictEqual(third.GetAddress(true, true, "xlA1", false), "$A$1", "Third previous match is A1");
    });

    QUnit.test("FindPrevious: iterates backwards by columns", function (assert) {
        initializeTest();
        ws.GetRange("A1").SetValue("200");
        ws.GetRange("B1").SetValue("x");
        ws.GetRange("C1").SetValue("200");
        ws.GetRange("A2").SetValue("y");
        ws.GetRange("B2").SetValue("200");
        ws.GetRange("C2").SetValue("z");

        const range = ws.GetRange("A1:C2");
        const first = range.Find("200", "C2", "xlValues", "xlWhole", "xlByColumns", "xlPrevious", false);
        const second = range.FindPrevious(first);
        const third = range.FindPrevious(second);

        assert.ok(first, "First result exists");
        assert.ok(second, "Second result exists");
        assert.ok(third, "Third result exists");

        assert.strictEqual(first.GetAddress(true, true, "xlA1", false), "$C$1", "First previous match is C1");
        assert.strictEqual(second.GetAddress(true, true, "xlA1", false), "$B$2", "Second previous match is B2");
        assert.strictEqual(third.GetAddress(true, true, "xlA1", false), "$A$1", "Third previous match is A1");
    });

    QUnit.test("Find: match case works correctly", function (assert) {
        initializeTest();
        ws.GetRange("A1").SetValue("Test");
        ws.GetRange("A2").SetValue("TEST");
        ws.GetRange("A3").SetValue("test");

        const range = ws.GetRange("A1:A3");

        const caseInsensitive = range.Find("test", "A1", "xlValues", "xlWhole", "xlByRows", "xlNext", false);
        const caseSensitive = range.Find("test", "A1", "xlValues", "xlWhole", "xlByRows", "xlNext", true);

        assert.ok(caseInsensitive, "Case-insensitive find returned a result");
        assert.ok(caseSensitive, "Case-sensitive find returned a result");

        assert.strictEqual(caseInsensitive.GetAddress(true, true, "xlA1", false), "$A$2", "Case-insensitive matched A2");
        assert.strictEqual(caseSensitive.GetAddress(true, true, "xlA1", false), "$A$3", "Case-sensitive matched exact case A3");
    });

    QUnit.test("Find: LookAt xlPart works correctly", function (assert) {
        initializeTest();
        ws.GetRange("A1").SetValue("abc");
        ws.GetRange("A2").SetValue("abc200xyz");
        ws.GetRange("A3").SetValue("200");

        const range = ws.GetRange("A1:A3");

        const whole = range.Find("200", "A1", "xlValues", "xlWhole", "xlByRows", "xlNext", false);
        const part = range.Find("200", "A1", "xlValues", "xlPart", "xlByRows", "xlNext", false);

        assert.ok(whole, "Whole search returned a result");
        assert.ok(part, "Part search returned a result");

        assert.strictEqual(whole.GetAddress(true, true, "xlA1", false), "$A$3", "Whole match found A3");
        assert.strictEqual(part.GetAddress(true, true, "xlA1", false), "$A$2", "Part match found A2");
    });

    QUnit.test("Find: starts after middle cell with xlByRows + xlNext", function (assert) {
        initializeTest();
        ws.GetRange("A1").SetValue("200");
        ws.GetRange("B1").SetValue("x");
        ws.GetRange("C1").SetValue("200");
        ws.GetRange("A2").SetValue("200");
        ws.GetRange("B2").SetValue("y");
        ws.GetRange("C2").SetValue("z");

        const range = ws.GetRange("A1:C2");
        const found = range.Find("200", "B1", "xlValues", "xlWhole", "xlByRows", "xlNext", false);

        assert.ok(found, "Find returned a range");
        assert.strictEqual(found.GetAddress(true, true, "xlA1", false), "$C$1", "Search starts after B1 and finds C1");
    });

    QUnit.test("Find: starts after middle cell with xlByColumns + xlNext", function (assert) {
        initializeTest();
        ws.GetRange("A1").SetValue("200");
        ws.GetRange("B1").SetValue("x");
        ws.GetRange("C1").SetValue("200");
        ws.GetRange("A2").SetValue("200");
        ws.GetRange("B2").SetValue("y");
        ws.GetRange("C2").SetValue("z");

        const range = ws.GetRange("A1:C2");
        const found = range.Find("200", "A1", "xlValues", "xlWhole", "xlByColumns", "xlNext", false);

        assert.ok(found, "Find returned a range");
        assert.strictEqual(found.GetAddress(true, true, "xlA1", false), "$A$2", "Search by columns starts after A1 and finds A2");
    });

    QUnit.test("Find: xlPrevious + xlByRows", function (assert) {
        initializeTest();
        ws.GetRange("A1").SetValue("200");
        ws.GetRange("B1").SetValue("x");
        ws.GetRange("C1").SetValue("200");
        ws.GetRange("A2").SetValue("200");
        ws.GetRange("B2").SetValue("y");
        ws.GetRange("C2").SetValue("z");

        const range = ws.GetRange("A1:C2");
        const found = range.Find("200", "B2", "xlValues", "xlWhole", "xlByRows", "xlPrevious", false);

        assert.ok(found, "Find returned a range");
        assert.strictEqual(found.GetAddress(true, true, "xlA1", false), "$A$2", "Previous by rows from B2 finds A2");
    });

    QUnit.test("Find: xlPrevious + xlByColumns", function (assert) {
        initializeTest();
        ws.GetRange("A1").SetValue("200");
        ws.GetRange("B1").SetValue("x");
        ws.GetRange("C1").SetValue("200");
        ws.GetRange("A2").SetValue("200");
        ws.GetRange("B2").SetValue("y");
        ws.GetRange("C2").SetValue("z");

        const range = ws.GetRange("A1:C2");
        const found = range.Find("200", "C2", "xlValues", "xlWhole", "xlByColumns", "xlPrevious", false);

        assert.ok(found, "Find returned a range");
        assert.strictEqual(found.GetAddress(true, true, "xlA1", false), "$C$1", "Previous by columns from C2 finds C1");
    });

    QUnit.test("Find: xlWhole vs xlPart", function (assert) {
        initializeTest();
        ws.GetRange("A1").SetValue("1200");
        ws.GetRange("A2").SetValue("200");
        ws.GetRange("A3").SetValue("abc200def");

        const range = ws.GetRange("A1:A3");

        const whole = range.Find("200", "A1", "xlValues", "xlWhole", "xlByRows", "xlNext", false);
        const part = range.Find("200", "A1", "xlValues", "xlPart", "xlByRows", "xlNext", false);

        assert.ok(whole, "Whole search found a result");
        assert.ok(part, "Part search found a result");

        assert.strictEqual(whole.GetAddress(true, true, "xlA1", false), "$A$2", "xlWhole finds exact 200");
        assert.strictEqual(part.GetAddress(true, true, "xlA1", false), "$A$2", "First xlPart result after A1 is A2");
    });

    QUnit.test("Find: xlPart wraps around correctly", function (assert) {
        initializeTest();
        ws.GetRange("A1").SetValue("asdf");
        ws.GetRange("A2").SetValue("abc200");
        ws.GetRange("A3").SetValue("x");
        ws.GetRange("A4").SetValue("200");

        const range = ws.GetRange("A1:A4");
        const found = range.Find("200", "A4", "xlValues", "xlPart", "xlByRows", "xlNext", false);

        assert.ok(found, "Find returned a range");
        assert.strictEqual(found.GetAddress(true, true, "xlA1", false), "$A$2", "Wrapped and found A2");
    });

    QUnit.test("FindNext: numeric duplicates by rows", function (assert) {
        initializeTest();
        ws.GetRange("A1").SetValue("200");
        ws.GetRange("A2").SetValue("200");
        ws.GetRange("B1").SetValue("200");
        ws.GetRange("C1").SetValue("200");
        console.log("here");
        const range = ws.GetRange("A1:C2");
        const first = range.Find("200", "A1", "xlValues", "xlWhole", "xlByRows", "xlNext", false);
        const second = range.FindNext(first);
        const third = range.FindNext(second);
        const fourth = range.FindNext(third);

        assert.strictEqual(first.GetAddress(true, true, "xlA1", false), "$B$1", "First is B1");
        assert.strictEqual(second.GetAddress(true, true, "xlA1", false), "$C$1", "Second is C1");
        assert.strictEqual(third.GetAddress(true, true, "xlA1", false), "$A$2", "Third is A2");
        assert.strictEqual(fourth.GetAddress(true, true, "xlA1", false), "$A$1", "Fourth wraps to A1");
    });

    QUnit.test("FindNext: numeric duplicates by columns", function (assert) {
        initializeTest();
        ws.GetRange("A1").SetValue("200");
        ws.GetRange("A2").SetValue("200");
        ws.GetRange("B1").SetValue("200");
        ws.GetRange("C1").SetValue("200");

        const range = ws.GetRange("A1:C2");
        const first = range.Find("200", "A1", "xlValues", "xlWhole", "xlByColumns", "xlNext", false);
        const second = range.FindNext(first);
        const third = range.FindNext(second);
        const fourth = range.FindNext(third);

        assert.strictEqual(first.GetAddress(true, true, "xlA1", false), "$A$2", "First is A2");
        assert.strictEqual(second.GetAddress(true, true, "xlA1", false), "$B$1", "Second is B1");
        assert.strictEqual(third.GetAddress(true, true, "xlA1", false), "$C$1", "Third is C1");
        assert.strictEqual(fourth.GetAddress(true, true, "xlA1", false), "$A$1", "Fourth wraps to A1");
    });

    QUnit.test("FindPrevious: numeric duplicates by rows", function (assert) {
        initializeTest();
        ws.GetRange("A1").SetValue("200");
        ws.GetRange("A2").SetValue("200");
        ws.GetRange("B1").SetValue("200");
        ws.GetRange("C1").SetValue("200");

        const range = ws.GetRange("A1:C2");
        const first = range.Find("200", "A1", "xlValues", "xlWhole", "xlByRows", "xlPrevious", false);
        const second = range.FindPrevious(first);
        const third = range.FindPrevious(second);
        const fourth = range.FindPrevious(third);

        assert.strictEqual(first.GetAddress(true, true, "xlA1", false), "$A$2", "First is A2");
        assert.strictEqual(second.GetAddress(true, true, "xlA1", false), "$C$1", "Second is C1");
        assert.strictEqual(third.GetAddress(true, true, "xlA1", false), "$B$1", "Third is B1");
        assert.strictEqual(fourth.GetAddress(true, true, "xlA1", false), "$A$1", "Fourth wraps to A1");
    });

    QUnit.test("FindPrevious: numeric duplicates by columns", function (assert) {
        initializeTest();
        ws.GetRange("A1").SetValue("200");
        ws.GetRange("A2").SetValue("200");
        ws.GetRange("B1").SetValue("200");
        ws.GetRange("C1").SetValue("200");

        const range = ws.GetRange("A1:C2");
        const first = range.Find("200", "A1", "xlValues", "xlWhole", "xlByColumns", "xlPrevious", false);
        const second = range.FindPrevious(first);
        const third = range.FindPrevious(second);
        const fourth = range.FindPrevious(third);

        assert.strictEqual(first.GetAddress(true, true, "xlA1", false), "$C$1", "First is C1");
        assert.strictEqual(second.GetAddress(true, true, "xlA1", false), "$B$1", "Second is B1");
        assert.strictEqual(third.GetAddress(true, true, "xlA1", false), "$A$2", "Third is A2");
        assert.strictEqual(fourth.GetAddress(true, true, "xlA1", false), "$A$1", "Fourth wraps to A1");
    });

    QUnit.test("Find: on non-active sheet returns result from that sheet", function (assert) {
        initializeTest();
        const sheet2 = AscTest.JsApi.AddSheet("FindSheet2_" + Date.now());
        sheet2.GetRange("B2").SetValue("hello");
        ws.SetActive();

        const found = sheet2.GetRange("A1:D4").Find("hello", "A1", "xlValues", "xlWhole", "xlByRows", "xlNext", false);

        assert.ok(found, "Find returned a range");
        assert.strictEqual(found.GetAddress(true, true, "xlA1", false), "$B$2", "Found in B2 on sheet2");

        sheet2.Delete();
    });

    QUnit.test("Find: returns null on non-active sheet when value absent", function (assert) {
        initializeTest();
        const sheet2 = AscTest.JsApi.AddSheet("FindSheet2Null_" + Date.now());
        sheet2.GetRange("A1").SetValue("other");
        ws.SetActive();

        const found = sheet2.GetRange("A1:D4").Find("missing", "A1", "xlValues", "xlWhole", "xlByRows", "xlNext", false);

        assert.strictEqual(found, null, "Returns null when value not found on non-active sheet");

        sheet2.Delete();
    });

    QUnit.test("FindNext: on non-active sheet iterates correctly", function (assert) {
        initializeTest();
        const sheet2 = AscTest.JsApi.AddSheet("FindNextSheet2_" + Date.now());
        sheet2.GetRange("A1").SetValue("x");
        sheet2.GetRange("B1").SetValue("x");
        sheet2.GetRange("C1").SetValue("x");
        ws.SetActive();

        const range = sheet2.GetRange("A1:C1");
        const first = range.Find("x", "A1", "xlValues", "xlWhole", "xlByRows", "xlNext", false);
        const second = range.FindNext(first);
        const third = range.FindNext(second);
        const fourth = range.FindNext(third);

        assert.strictEqual(first.GetAddress(true, true, "xlA1", false), "$B$1", "First is B1");
        assert.strictEqual(second.GetAddress(true, true, "xlA1", false), "$C$1", "Second is C1");
        assert.strictEqual(third.GetAddress(true, true, "xlA1", false), "$A$1", "Third wraps to A1");
        assert.strictEqual(fourth.GetAddress(true, true, "xlA1", false), "$B$1", "Fourth wraps to B1");

        sheet2.Delete();
    });

    QUnit.test("FindPrevious: on non-active sheet iterates correctly", function (assert) {
        initializeTest();
        const sheet2 = AscTest.JsApi.AddSheet("FindPrevSheet2_" + Date.now());
        sheet2.GetRange("A1").SetValue("y");
        sheet2.GetRange("B1").SetValue("y");
        sheet2.GetRange("C1").SetValue("y");
        ws.SetActive();

        const range = sheet2.GetRange("A1:C1");
        const first = range.Find("y", "A1", "xlValues", "xlWhole", "xlByRows", "xlPrevious", false);
        const second = range.FindPrevious(first);
        const third = range.FindPrevious(second);

        assert.strictEqual(first.GetAddress(true, true, "xlA1", false), "$C$1", "First is C1 (xlPrevious wraps back from A1)");
        assert.strictEqual(second.GetAddress(true, true, "xlA1", false), "$B$1", "Second is B1");
        assert.strictEqual(third.GetAddress(true, true, "xlA1", false), "$A$1", "Third is A1");

        sheet2.Delete();
    });

    QUnit.test("Find: active sheet result unaffected when non-active sheet has same value", function (assert) {
        initializeTest();
        ws.GetRange("A1").SetValue("dup");
        const sheet2 = AscTest.JsApi.AddSheet("FindDupSheet2_" + Date.now());
        sheet2.GetRange("C3").SetValue("dup");
        ws.SetActive();

        const foundOnWs = ws.GetRange("A1:D4").Find("dup", "A1", "xlValues", "xlWhole", "xlByRows", "xlNext", false);
        const foundOnSheet2 = sheet2.GetRange("A1:D4").Find("dup", "A1", "xlValues", "xlWhole", "xlByRows", "xlNext", false);

        assert.strictEqual(foundOnWs.GetAddress(true, true, "xlA1", false), "$A$1", "Found A1 on active sheet");
        assert.strictEqual(foundOnSheet2.GetAddress(true, true, "xlA1", false), "$C$3", "Found C3 on non-active sheet");

        sheet2.Delete();
    });

    QUnit.test("FindNext: without After argument starts from first match", function (assert) {
        initializeTest();
        ws.GetRange("A1").SetValue("z");
        ws.GetRange("B1").SetValue("z");
        ws.GetRange("C1").SetValue("z");

        const range = ws.GetRange("A1:C1");
        const first = range.Find("z", "A1", "xlValues", "xlWhole", "xlByRows", "xlNext", false);
        const second = range.FindNext(first);
        const third = range.FindNext(second);

        assert.strictEqual(first.GetAddress(true, true, "xlA1", false), "$B$1", "First match is B1");
        assert.strictEqual(second.GetAddress(true, true, "xlA1", false), "$C$1", "FindNext gives C1");
        assert.strictEqual(third.GetAddress(true, true, "xlA1", false), "$A$1", "FindNext wraps to A1");
    });

    QUnit.test("Find: case-sensitive on non-active sheet finds only matching case", function (assert) {
        initializeTest();
        const sheet2 = AscTest.JsApi.AddSheet("FindCaseSheet2_" + Date.now());
        sheet2.GetRange("A1").SetValue("Hello");
        sheet2.GetRange("B1").SetValue("hello");
        sheet2.GetRange("C1").SetValue("HELLO");
        ws.SetActive();

        const range = sheet2.GetRange("A1:C1");
        const found = range.Find("hello", "A1", "xlValues", "xlWhole", "xlByRows", "xlNext", true);

        assert.ok(found, "Find returned a range");
        assert.strictEqual(found.GetAddress(true, true, "xlA1", false), "$B$1", "Only lowercase hello matched");

        sheet2.Delete();
    });

    QUnit.test("Find: case-insensitive on non-active sheet finds all variants", function (assert) {
        initializeTest();
        const sheet2 = AscTest.JsApi.AddSheet("FindCaseInsSheet2_" + Date.now());
        sheet2.GetRange("A1").SetValue("Hello");
        sheet2.GetRange("B1").SetValue("hello");
        sheet2.GetRange("C1").SetValue("HELLO");
        ws.SetActive();

        const range = sheet2.GetRange("A1:C1");
        const first = range.Find("hello", "A1", "xlValues", "xlWhole", "xlByRows", "xlNext", false);
        const second = range.FindNext(first);
        const third = range.FindNext(second);

        assert.strictEqual(first.GetAddress(true, true, "xlA1", false), "$B$1", "First: hello at B1");
        assert.strictEqual(second.GetAddress(true, true, "xlA1", false), "$C$1", "Second: HELLO at C1");
        assert.strictEqual(third.GetAddress(true, true, "xlA1", false), "$A$1", "Third: Hello at A1");

        sheet2.Delete();
    });

    QUnit.test("Find: case-sensitive returns null when case does not match on non-active sheet", function (assert) {
        initializeTest();
        const sheet2 = AscTest.JsApi.AddSheet("FindCaseNullSheet2_" + Date.now());
        sheet2.GetRange("A1").SetValue("Hello");
        sheet2.GetRange("B1").SetValue("HELLO");
        ws.SetActive();

        const found = sheet2.GetRange("A1:B1").Find("hello", "A1", "xlValues", "xlWhole", "xlByRows", "xlNext", true);

        assert.strictEqual(found, null, "Case-sensitive find returns null when no exact match");

        sheet2.Delete();
    });

    QUnit.test("Find: case-sensitive active sheet vs non-active sheet with same mixed-case values", function (assert) {
        initializeTest();
        ws.GetRange("A1").SetValue("Word");
        ws.GetRange("B1").SetValue("word");
        const sheet2 = AscTest.JsApi.AddSheet("FindCase2Sheets_" + Date.now());
        sheet2.GetRange("A1").SetValue("word");
        sheet2.GetRange("B1").SetValue("Word");
        ws.SetActive();

        const foundOnWs = ws.GetRange("A1:B1").Find("word", "A1", "xlValues", "xlWhole", "xlByRows", "xlNext", true);
        const foundOnSheet2 = sheet2.GetRange("A1:B1").Find("word", "A1", "xlValues", "xlWhole", "xlByRows", "xlNext", true);

        assert.strictEqual(foundOnWs.GetAddress(true, true, "xlA1", false), "$B$1", "Active sheet: lowercase word at B1");
        assert.strictEqual(foundOnSheet2.GetAddress(true, true, "xlA1", false), "$A$1", "Non-active sheet: lowercase word at A1");

        sheet2.Delete();
    });

    QUnit.test("Find: xlPart match case-sensitive on non-active sheet", function (assert) {
        initializeTest();
        const sheet2 = AscTest.JsApi.AddSheet("FindPartCaseSheet2_" + Date.now());
        sheet2.GetRange("A1").SetValue("FooBar");
        sheet2.GetRange("B1").SetValue("foobar");
        sheet2.GetRange("C1").SetValue("FOOBAR");
        ws.SetActive();

        const range = sheet2.GetRange("A1:C1");
        const found = range.Find("foo", "A1", "xlValues", "xlPart", "xlByRows", "xlNext", true);
        const second = range.FindNext(found);

        assert.ok(found, "Find returned a range");
        assert.strictEqual(found.GetAddress(true, true, "xlA1", false), "$B$1", "xlPart case-sensitive: only foobar matched");
        assert.strictEqual(second.GetAddress(true, true, "xlA1", false), "$B$1", "FindNext wraps to same cell — only one match");

        sheet2.Delete();
    });

    QUnit.test("FindNext: case-sensitive on non-active sheet skips non-matching case", function (assert) {
        initializeTest();
        const sheet2 = AscTest.JsApi.AddSheet("FindNextCaseSheet2_" + Date.now());
        sheet2.GetRange("A1").SetValue("test");
        sheet2.GetRange("B1").SetValue("Test");
        sheet2.GetRange("C1").SetValue("test");
        ws.SetActive();

        const range = sheet2.GetRange("A1:C1");
        const first = range.Find("test", "A1", "xlValues", "xlWhole", "xlByRows", "xlNext", true);
        const second = range.FindNext(first);
        const third = range.FindNext(second);

        assert.strictEqual(first.GetAddress(true, true, "xlA1", false), "$C$1", "First: test at C1 (after A1)");
        assert.strictEqual(second.GetAddress(true, true, "xlA1", false), "$A$1", "Second: test at A1 (wraps, skips Test at B1)");
        assert.strictEqual(third.GetAddress(true, true, "xlA1", false), "$C$1", "Third: back to C1");

        sheet2.Delete();
    });

	QUnit.test("Clear", function (assert) {
		ws.GetRange("A1").SetValue("test");
		assert.strictEqual(ws.GetRange("A1").Clear(), true, "Clear returns true");
		assert.strictEqual(ws.GetRange("A1").GetValue(), "", "Cell is empty after Clear");
	});

	QUnit.test("SetOffset", function (assert) {
		const range = ws.GetRange("A1");
		assert.strictEqual(range.SetOffset(2, 2), true, "SetOffset returns true");
		assert.strictEqual(range.GetAddress(false, false, "xlA1", false), "C3", "Range address is C3 after SetOffset(2, 2) from A1");
	});

	QUnit.test("SetFontColor", function (assert) {
		const range = ws.GetRange("A1");
		const color = AscTest.JsApi.CreateColorFromRGB(255, 0, 0);
		assert.strictEqual(range.SetFontColor(color), true, "SetFontColor returns true");
	});

	QUnit.test("SetHidden", function (assert) {
		const sheet = AscTest.JsApi.GetActiveSheet();
		const colRange = sheet.GetRangeByNumber(0, 0).GetEntireColumn();

		assert.strictEqual(colRange.SetHidden(true), true, "SetHidden returns true");
		assert.strictEqual(colRange.GetHidden(), true, "Column is hidden after SetHidden(true)");

		assert.strictEqual(colRange.SetHidden(false), true, "SetHidden returns true");
		assert.strictEqual(colRange.GetHidden(), false, "Column is visible after SetHidden(false)");
	});

	QUnit.test("SetRowHeight", function (assert) {
		const range = ws.GetRange("A1");
		assert.strictEqual(range.SetRowHeight(30), true, "SetRowHeight returns true");
		assert.strictEqual(range.GetRowHeight(), 30, "GetRowHeight returns the value that was set");
	});

	QUnit.test("SetFontSize", function (assert) {
		const range = ws.GetRange("A1");
		assert.strictEqual(range.SetFontSize(14), true, "SetFontSize returns true");
	});

	QUnit.test("SetFontName", function (assert) {
		const range = ws.GetRange("A1");
		assert.strictEqual(range.SetFontName("Arial"), true, "SetFontName returns true");
	});

	QUnit.test("SetBold", function (assert) {
		const range = ws.GetRange("A1");
		assert.strictEqual(range.SetBold(true), true, "SetBold returns true");
	});

	QUnit.test("SetItalic", function (assert) {
		const range = ws.GetRange("A1");
		assert.strictEqual(range.SetItalic(true), true, "SetItalic returns true");
	});

	QUnit.test("SetUnderline", function (assert) {
		const range = ws.GetRange("A1");
		assert.strictEqual(range.SetUnderline("single"), true, "SetUnderline returns true");
	});

	QUnit.test("SetStrikeout", function (assert) {
		const range = ws.GetRange("A1");
		assert.strictEqual(range.SetStrikeout(true), true, "SetStrikeout returns true");
	});

	QUnit.test("SetWrap", function (assert) {
		const range = ws.GetRange("A1");
		assert.strictEqual(range.SetWrap(true), true, "SetWrap returns true");
		assert.strictEqual(range.GetWrapText(), true, "GetWrapText returns true after SetWrap(true)");

		assert.strictEqual(range.SetWrap(false), true, "SetWrap returns true");
		assert.strictEqual(range.GetWrapText(), false, "GetWrapText returns false after SetWrap(false)");
	});

	QUnit.test("SetFillColor", function (assert) {
		const range = ws.GetRange("A1");
		const color = AscTest.JsApi.CreateColorFromRGB(0, 255, 0);

		assert.strictEqual(range.SetFillColor(color), true, "SetFillColor returns true");
		const fillColor = range.GetFillColor();
		assert.ok(fillColor && typeof fillColor === "object", "GetFillColor returns a color object after SetFillColor");

		assert.strictEqual(range.SetFillColor("No Fill"), true, "SetFillColor returns true for No Fill");
		assert.strictEqual(range.GetFillColor(), "No Fill", "GetFillColor returns 'No Fill' after clearing fill");
	});

	QUnit.test("SetNumberFormat", function (assert) {
		const range = ws.GetRange("A1");
		assert.strictEqual(range.SetNumberFormat("0.00"), true, "SetNumberFormat returns true");
		assert.strictEqual(range.GetNumberFormat(), "0.00", "GetNumberFormat returns the format that was set");
	});

	QUnit.test("SetBorders", function (assert) {
		const range = ws.GetRange("A1");
		const color = AscTest.JsApi.CreateColorFromRGB(0, 0, 0);
		assert.strictEqual(range.SetBorders("Bottom", "Thin", color), true, "SetBorders returns true");
	});

	QUnit.test("SetBorders: any case and All", function (assert) {
		const color = AscTest.JsApi.CreateColorFromRGB(0, 0, 0);
		const thin = Asc.c_oAscBorderStyles.Thin;
		ws.GetRange("A1:Z100").Clear();

		ws.GetRange("E5").SetBorders("bottom", "Thin", color);
		assert.strictEqual(ws.GetRange("E5").range.getBorder().b.s, thin, "Lower case \"bottom\" sets the bottom border");

		ws.GetRange("B2:C3").SetBorders("All", "Thin", color);
		const b2 = ws.GetRange("B2").range.getBorder();
		const c3 = ws.GetRange("C3").range.getBorder();
		assert.strictEqual(b2.t.s, thin, "\"All\" sets the top border");
		assert.strictEqual(b2.l.s, thin, "\"All\" sets the left border");
		assert.strictEqual(b2.r.s, thin, "\"All\" sets the inside vertical border");
		assert.strictEqual(c3.b.s, thin, "\"All\" sets the bottom border");
		assert.strictEqual(c3.t.s, thin, "\"All\" sets the inside horizontal border");

		ws.GetRange("E7").SetBorders("all", "thin", color);
		assert.strictEqual(ws.GetRange("E7").range.getBorder().t.s, thin, "Lower case \"thin\" sets a thin border");
		ws.GetRange("E9").SetBorders("top", "MEDIUMDASHED", color);
		assert.strictEqual(ws.GetRange("E9").range.getBorder().t.s, Asc.c_oAscBorderStyles.MediumDashed, "Upper case \"MEDIUMDASHED\" sets a medium dashed border");
		ws.GetRange("A1:Z100").Clear();
	});

	QUnit.test("Merge / UnMerge", function (assert) {
		const range = ws.GetRange("B2:C3");
		assert.strictEqual(range.Merge(false), true, "Merge returns true");
		assert.strictEqual(range.UnMerge(), true, "UnMerge returns true");
	});

	QUnit.test("ForEach", function (assert) {
		ws.GetRange("A1").SetValue("1");
		ws.GetRange("A2").SetValue("2");
		const cells = [];
		assert.strictEqual(ws.GetRange("A1:A2").ForEach(function (cell) { cells.push(cell.GetValue()); }), true, "ForEach returns true when callback is a function");
		assert.strictEqual(ws.GetRange("A1:A2").ForEach(null), false, "ForEach returns false when callback is not a function");
	});

	QUnit.test("Select", function (assert) {
		assert.strictEqual(ws.GetRange("A1").Select(), true, "Select returns true for range on active sheet");
	});

    QUnit.test("SetFormula / GetFormula", function (assert) {
        initializeTest();

        // exported
        assert.strictEqual(typeof ws.GetRange("A1").SetFormula, "function", "SetFormula is exported");
        assert.strictEqual(typeof ws.GetRange("A1").GetFormula, "function", "GetFormula is exported");

        // literal number
        assert.strictEqual(ws.GetRange("A1").SetFormula(42), true, "SetFormula(number) returns true");
        assert.strictEqual(ws.GetRange("A1").GetValue(), 42, "number: GetValue returns 42");
        assert.strictEqual(ws.GetRange("A1").GetFormula(), "42", "number: GetFormula returns string — no formula");

        // plain string
        ws.GetRange("A1").SetFormula("Hello");
        assert.strictEqual(ws.GetRange("A1").GetValue(), "Hello", "string: GetValue returns text");
        assert.strictEqual(ws.GetRange("A1").GetFormula(), "Hello", "string: GetFormula returns text — no formula");

        // formula string
        assert.strictEqual(ws.GetRange("A1").SetFormula("=1+2"), true, "SetFormula(formula) returns true");
        assert.strictEqual(ws.GetRange("A1").GetValue(), 3, "formula =1+2: GetValue returns 3");
        assert.strictEqual(ws.GetRange("A1").GetFormula(), "=1+2", "formula =1+2: GetFormula returns formula text");

        // formula referencing other cells
        ws.GetRange("B1").SetValue(10);
        ws.GetRange("B2").SetValue(20);
        ws.GetRange("A1").SetFormula("=SUM(B1:B2)");
        assert.strictEqual(ws.GetRange("A1").GetValue(), 30, "=SUM(B1:B2): GetValue returns 30");
        assert.strictEqual(ws.GetRange("A1").GetFormula(), "=SUM(B1:B2)", "=SUM(B1:B2): GetFormula returns formula text");

        // overwrite formula with plain value clears formula
        ws.GetRange("A1").SetFormula("=10+5");
        assert.strictEqual(ws.GetRange("A1").GetValue(), 15, "overwrite: formula evaluates to 15 before overwrite");
        ws.GetRange("A1").SetFormula(99);
        assert.strictEqual(ws.GetRange("A1").GetValue(), 99, "overwrite: GetValue returns 99 after overwrite");
        assert.strictEqual(ws.GetRange("A1").GetFormula(), "99", "overwrite: GetFormula returns string — no formula");

        // Formula property getter / setter
        ws.GetRange("A1").Formula = "=2*3";
        assert.strictEqual(ws.GetRange("A1").GetValue(), 6, "Formula setter: evaluates =2*3 to 6");
        assert.strictEqual(ws.GetRange("A1").Formula, "=2*3", "Formula getter: returns formula text");
        ws.GetRange("A1").Formula = 7;
        assert.strictEqual(ws.GetRange("A1").Formula, "7", "Formula getter: falls back to string value when no formula");
    });

    QUnit.test("FillDown / FillUp / FillRight / FillLeft", function (assert) {
        initializeTest();
        ws.GetRange("A1").SetValue("1");
        assert.strictEqual(ws.GetRange("A1:A3").FillDown(), true, "FillDown returns true");
        assert.strictEqual(ws.GetRange("A3").GetValue(), 1, "FillDown copies the top row into the last row");

        ws.GetRange("B3").SetValue("2");
        assert.strictEqual(ws.GetRange("B1:B3").FillUp(), true, "FillUp returns true");
        assert.strictEqual(ws.GetRange("B1").GetValue(), 2, "FillUp copies the bottom row into the first row");

        ws.GetRange("C1").SetValue("3");
        assert.strictEqual(ws.GetRange("C1:E1").FillRight(), true, "FillRight returns true");
        assert.strictEqual(ws.GetRange("E1").GetValue(), 3, "FillRight copies the first column into the last column");

        ws.GetRange("H1").SetValue("4");
        assert.strictEqual(ws.GetRange("F1:H1").FillLeft(), true, "FillLeft returns true");
        assert.strictEqual(ws.GetRange("F1").GetValue(), 4, "FillLeft copies the last column into the first column");
    });

    QUnit.test("InsertRows / InsertColumns", function (assert) {
        initializeTest();
        ws.GetRange("A1").SetValue("top");
        ws.GetRange("A2").SetValue("bottom");
        ws.GetRange("A2").InsertRows();
        assert.strictEqual(ws.GetRange("A3").GetValue(), "bottom", "InsertRows shifts cells down");

        ws.GetRange("B1").SetValue("left");
        ws.GetRange("B1").InsertColumns();
        assert.strictEqual(ws.GetRange("C1").GetValue(), "left", "InsertColumns shifts cells right");
    });
});
