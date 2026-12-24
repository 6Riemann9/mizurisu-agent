import { describe, expect, it } from "vitest";
import { inspectExcel } from "../office/excel";
import { LEGACY_XLS_UNSUPPORTED_MSG, parseDelimitedText } from "../office/delimited";
import { excelBytesToUniverWorkbook } from "../office/univer-bridge";

describe("RFC 4180 CSV/TSV 解析器与旧版 .xls 安全隔离", () => {
  it("正确解析 UTF-8 BOM、引号内逗号、转义双引号、换行、数字/布尔及前导零编号", () => {
    const csv =
      '\uFEFF编号,城市,营收,增长率,启用,备注\r\n00123,"北京,海淀",520,0.18,true,"含""引号""与\n换行"\r\n00456,上海,-42.5,false,,';
    const rows = parseDelimitedText(csv, ",");
    expect(rows).toEqual([
      ["编号", "城市", "营收", "增长率", "启用", "备注"],
      ["00123", "北京,海淀", 520, 0.18, true, '含"引号"与\n换行'],
      ["00456", "上海", -42.5, false, null, null],
    ]);
  });

  it("支持 TSV 制表符分隔解析并通过 inspectExcel 正常工作", async () => {
    const tsv = "指标\t数值\nQ1营收\t1280\nQ2营收\t1560";
    const bytes = new TextEncoder().encode(tsv);
    const info = await inspectExcel(bytes, "report.tsv");
    expect(info.format).toBe("csv");
    expect(info.sheets[0].rowCount).toBe(3);
  });

  it("明确拒绝旧版 .xls 二进制格式以避免 SheetJS 历史 CVE 风险", async () => {
    const dummy = new Uint8Array([0xd0, 0xcf, 0x11, 0xe0]);
    await expect(inspectExcel(dummy, "legacy.xls")).rejects.toThrow(LEGACY_XLS_UNSUPPORTED_MSG);
    await expect(excelBytesToUniverWorkbook(dummy, "legacy.xls")).rejects.toThrow(
      LEGACY_XLS_UNSUPPORTED_MSG
    );
  });
});
