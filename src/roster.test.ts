import { describe, expect, it } from "vitest";
import { formatRosterDate, inferTargetDate } from "./roster";

describe("inferTargetDate", () => {
  it("ファイル名の日付の前日を返す", () => {
    const date = inferTargetDate("トムテン給食_申込者リスト_20260722.xlsx");
    expect(formatRosterDate(date)).toBe("7/21(火)");
  });

  it("月をまたぐ前日を返す", () => {
    const date = inferTargetDate("list_20260801.xlsx");
    expect(formatRosterDate(date)).toBe("7/31(金)");
  });
});
