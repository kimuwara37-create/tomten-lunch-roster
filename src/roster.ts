import ExcelJS from "exceljs";

export const GROUPS = [
  { sheetName: "ふわふわ", classes: ["ふわふわ"] },
  { sheetName: "モモ", classes: ["モモ"] },
  { sheetName: "年少", classes: ["ひつじ", "りす", "うさぎ"] },
  { sheetName: "年中", classes: ["ちゅうりっぷ", "すみれ"] },
  { sheetName: "年長", classes: ["そら", "てんし"] },
] as const;

export type RosterEntry = {
  className: string;
  name: string;
  sourceRow: number;
};

export type ParsedRoster = {
  entries: RosterEntry[];
  sourceRows: number;
  targetDate: Date;
};

const normalize = (value: unknown) =>
  String(value ?? "")
    .replace(/\s+/g, "")
    .trim();

const displayText = (value: unknown) => {
  if (value && typeof value === "object" && "text" in value) {
    return String((value as { text: unknown }).text ?? "");
  }
  return String(value ?? "").trim();
};

export function inferTargetDate(now = new Date()): Date {
  const tokyo = new Date(now.getTime() + 9 * 3600000);
  const date = new Date(tokyo.getUTCFullYear(), tokyo.getUTCMonth(), tokyo.getUTCDate());
  if (tokyo.getUTCHours() >= 16) date.setDate(date.getDate() + 1);
  while (date.getDay() === 6 || date.getDay() === 0) date.setDate(date.getDate() + 1);
  return date;
}

export function dateInputValue(date: Date) {
  return [date.getFullYear(), String(date.getMonth()+1).padStart(2,"0"),
    String(date.getDate()).padStart(2,"0")].join("-");
}

export function formatRosterDate(date: Date) {
  const weekdays = ["日", "月", "火", "水", "木", "金", "土"];
  return `${date.getMonth() + 1}/${date.getDate()}(${weekdays[date.getDay()]})`;
}

function findHeaderIndexes(row: ExcelJS.Row) {
  const indexes = new Map<string, number>();
  row.eachCell({ includeEmpty: false }, (cell, columnNumber) => {
    indexes.set(normalize(displayText(cell.value)), columnNumber);
  });

  const required = ["状態", "クラス", "ふりがな", "給食注文"];
  const missing = required.filter((header) => !indexes.has(header));
  if (missing.length > 0) {
    throw new Error(`必要な列が見つかりません：${missing.join("、")}`);
  }

  return {
    status: indexes.get("状態")!,
    className: indexes.get("クラス")!,
    name: indexes.get("ふりがな")!,
    lunch: indexes.get("給食注文")!,
  };
}

export async function parseRoster(
  input: ArrayBuffer,
  targetDate = inferTargetDate(),
): Promise<ParsedRoster> {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(input);
  const sheet = workbook.worksheets[0];
  if (!sheet) throw new Error("Excelにシートがありません。");

  const headers = findHeaderIndexes(sheet.getRow(1));
  const validClasses = new Set<string>(
    GROUPS.flatMap((group) => [...group.classes]),
  );
  const entries: RosterEntry[] = [];

  for (let rowNumber = 2; rowNumber <= sheet.rowCount; rowNumber += 1) {
    const row = sheet.getRow(rowNumber);
    const status = normalize(displayText(row.getCell(headers.status).value));
    const lunch = normalize(displayText(row.getCell(headers.lunch).value));
    const className = displayText(row.getCell(headers.className).value);
    const name = displayText(row.getCell(headers.name).value);

    if (
      status === "〇" &&
      lunch === "〇" &&
      validClasses.has(className) &&
      name
    ) {
      entries.push({ className, name, sourceRow: rowNumber });
    }
  }

  if (entries.length === 0) {
    throw new Error("給食申込者が見つかりませんでした。");
  }

  return {
    entries,
    sourceRows: Math.max(0, sheet.rowCount - 1),
    targetDate,
  };
}

function addRosterSheet(
  workbook: ExcelJS.Workbook,
  sheetName: string,
  classes: readonly string[],
  allEntries: RosterEntry[],
  date: Date,
) {
  const sheet = workbook.addWorksheet(sheetName, {
    pageSetup: {
      paperSize: 9,
      orientation: "portrait",
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 1,
      margins: {
        left: 0.25,
        right: 0.25,
        top: 0.3,
        bottom: 0.3,
        header: 0,
        footer: 0,
      },
    },
    views: [{ showGridLines: false }],
  });

  sheet.columns = [
    { key: "number", width: 5.5 },
    { key: "class", width: 13 },
    { key: "name", width: 27 },
    { key: "lunch", width: 6.5 },
    { key: "check", width: 4.5 },
    { key: "note", width: 25 },
    { key: "writer", width: 11 },
  ];

  sheet.mergeCells("A1:C1");
  sheet.mergeCells("D1:G1");
  sheet.getCell("A1").value = `${formatRosterDate(date)}トムテン給食`;
  sheet.getCell("D1").value = sheetName;
  sheet.getRow(1).height = 32;

  for (const address of ["A1", "D1"]) {
    const cell = sheet.getCell(address);
    cell.font = { name: "Yu Gothic", size: 17, bold: true };
    cell.alignment = {
      vertical: "middle",
      horizontal: address === "D1" ? "center" : "left",
    };
  }

  const header = sheet.getRow(2);
  header.values = ["No.", "クラス", "名前", "給食", "□", "備考欄", "記入者"];
  header.height = 24;
  header.font = { name: "Yu Gothic", size: 11, bold: true };
  header.alignment = { vertical: "middle", horizontal: "center" };
  header.fill = {
    type: "pattern",
    pattern: "solid",
    fgColor: { argb: "FFF8EDE3" },
  };

  const entries = classes.flatMap((className) =>
    allEntries.filter((entry) => entry.className === className),
  );
  const minimumRows = Math.max(35, entries.length);

  for (let index = 0; index < minimumRows; index += 1) {
    const row = sheet.getRow(index + 3);
    const entry = entries[index];
    row.height = 18.5;
    row.values = entry
      ? [index + 1, entry.className, entry.name, "○", null, null, null]
      : [null, null, null, null, null, null, null];
    row.font = { name: "Yu Gothic", size: 10.5 };
    row.alignment = { vertical: "middle" };
    row.getCell(1).alignment = { vertical: "middle", horizontal: "right" };
    row.getCell(4).alignment = { vertical: "middle", horizontal: "center" };
    row.getCell(5).alignment = { vertical: "middle", horizontal: "center" };
  }

  for (let rowNumber = 2; rowNumber <= minimumRows + 2; rowNumber += 1) {
    for (let columnNumber = 1; columnNumber <= 7; columnNumber += 1) {
      const cell = sheet.getRow(rowNumber).getCell(columnNumber);
      cell.border = {
        top: { style: "thin", color: { argb: "FF333333" } },
        left: { style: "thin", color: { argb: "FF333333" } },
        bottom: { style: "thin", color: { argb: "FF333333" } },
        right: { style: "thin", color: { argb: "FF333333" } },
      };
    }
  }

  sheet.pageSetup.printArea = `A1:G${minimumRows + 2}`;
  sheet.pageSetup.horizontalCentered = true;
  sheet.headerFooter.oddFooter = "&R&P / &N";
}

export async function buildRosterWorkbook(
  input: ArrayBuffer,
  targetDate = inferTargetDate(),
) {
  const parsed = await parseRoster(input, targetDate);
  const output = new ExcelJS.Workbook();
  output.creator = "認定向山こども園";
  output.created = new Date();

  for (const group of GROUPS) {
    addRosterSheet(
      output,
      group.sheetName,
      group.classes,
      parsed.entries,
      parsed.targetDate,
    );
  }

  const dateCode = [
    parsed.targetDate.getFullYear(),
    String(parsed.targetDate.getMonth() + 1).padStart(2, "0"),
    String(parsed.targetDate.getDate()).padStart(2, "0"),
  ].join("");

  return {
    workbook: output,
    parsed,
    outputFileName: `${dateCode}_トムテン給食名簿.xlsx`,
  };
}
