import { expect, it } from "vitest";
import ExcelJS from "exceljs";
import { buildRosterWorkbook, dateInputValue, inferTargetDate } from "./roster";

it.each([
  ["2026-12-21T08:00", "2026-12-21"],
  ["2026-12-21T15:59", "2026-12-21"],
  ["2026-12-21T16:00", "2026-12-22"],
  ["2026-12-22T17:00", "2026-12-23"],
  ["2026-12-23T17:00", "2026-12-24"],
  ["2026-12-24T17:00", "2026-12-25"],
  ["2026-12-25T17:00", "2026-12-28"],
  ["2026-12-26T08:00", "2026-12-28"],
  ["2026-12-27T17:00", "2026-12-28"],
  ["2026-12-31T17:00", "2027-01-01"],
])("%s JST", (time, expected) => {
  expect(dateInputValue(inferTargetDate(new Date(time + ":00+09:00")))).toBe(expected);
});

it("選択した日を全シートとファイル名に使用する", async () => {
  const input = new ExcelJS.Workbook();
  const sheet = input.addWorksheet("申込");
  sheet.addRow(["状態","クラス","ふりがな","給食注文"]);
  sheet.addRow(["〇","そら","てすと","〇"]);
  const result = await buildRosterWorkbook(await input.xlsx.writeBuffer(), new Date(2027,0,5));
  expect(result.outputFileName).toBe("20270105_トムテン給食名簿.xlsx");
  const saved = new ExcelJS.Workbook();
  await saved.xlsx.load(await result.workbook.xlsx.writeBuffer());
  expect(saved.worksheets).toHaveLength(5);
  for (const page of saved.worksheets) expect(page.getCell("A1").value).toBe("1/5(火)トムテン給食");
});
