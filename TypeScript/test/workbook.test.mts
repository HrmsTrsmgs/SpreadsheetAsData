import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import { test } from "node:test";
import { openWorkbook } from "../src/workbook.mts";

test("シート名とセル参照からセルの数値を取得できる", async () => {
    const bytes = await readFile(new URL("../../TestData/Book1.xlsx", import.meta.url));
    const workbook = await openWorkbook(bytes);

    assert.equal(workbook.sheet("Sheet1").cell("A1").value, 1);
});
