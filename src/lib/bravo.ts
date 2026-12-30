import type { ColumnConfig, DataType, HeaderShape, RawCell, RawSheet } from "./excel-types";

export interface BravoField {
  id: string;
  name: string;
  dataType: DataType;
  /** Header in Bravo's "Bảng kê chứng từ"; "|" separates the two header rows. */
  header: string;
}

/**
 * Field dictionary F001-F074 from sheet 02_Tu_dien_Truong (v0.2) of the bravo-data-standardization
 * repository. Account and object codes are text, so 112101 is never summed or reformatted. F069 is
 * a date with a time, kept as text because the "date" type here holds a day only.
 */
export const BRAVO_FIELDS: BravoField[] = [
  { id: "F001", name: "Mã chứng từ", dataType: "text", header: "Mã Ct" },
  { id: "F002", name: "Ngày chứng từ", dataType: "date", header: "Chứng từ|Ngày" },
  { id: "F003", name: "Số chứng từ", dataType: "text", header: "Chứng từ|Số" },
  { id: "F004", name: "Diễn giải", dataType: "text", header: "Diễn giải" },
  { id: "F005", name: "Mã giao dịch", dataType: "text", header: "Mã giao dịch" },
  { id: "F006", name: "Số tiền hạch toán", dataType: "number", header: "Tiền" },
  { id: "F007", name: "Tài khoản Nợ", dataType: "text", header: "Tài khoản|Nợ" },
  { id: "F008", name: "Tài khoản Có", dataType: "text", header: "Tài khoản|Có" },
  { id: "F009", name: "Mã tiền tệ", dataType: "text", header: "Mã Tiền tệ" },
  { id: "F010", name: "Tỷ giá", dataType: "number", header: "Tỷ giá" },
  { id: "F011", name: "Mã đối tượng đại diện", dataType: "text", header: "Đối tượng đại diện" },
  {
    id: "F012",
    name: "Tên đối tượng đại diện",
    dataType: "text",
    header: "Tên đối tượng đại diện",
  },
  { id: "F013", name: "Mã đối tượng chi tiết", dataType: "text", header: "Đối tượng chi tiết" },
  { id: "F014", name: "Tên đối tượng chi tiết", dataType: "text", header: "Tên đối tượng" },
  { id: "F015", name: "Mã ĐT bù trừ Nợ", dataType: "text", header: "Mã ĐT bù trừ|Nợ" },
  { id: "F016", name: "Mã ĐT bù trừ Có", dataType: "text", header: "Mã ĐT bù trừ|Có" },
  { id: "F017", name: "Tên ĐT bù trừ Nợ", dataType: "text", header: "Tên ĐT bù trừ|Nợ" },
  { id: "F018", name: "Tên ĐT bù trừ Có", dataType: "text", header: "Tên ĐT bù trừ|Có" },
  { id: "F019", name: "Mã bộ phận", dataType: "text", header: "Bộ phận" },
  { id: "F020", name: "Mã khoản mục phí cấp 1", dataType: "text", header: "Khoản mục phí cấp 1" },
  { id: "F021", name: "Mã khoản mục phí", dataType: "text", header: "Khoản mục phí" },
  { id: "F022", name: "Tên khoản mục phí", dataType: "text", header: "Tên KM" },
  { id: "F023", name: "Mã công đoạn", dataType: "text", header: "Mã công đoạn" },
  {
    id: "F024",
    name: "Mã dự án/công trình/sản phẩm",
    dataType: "text",
    header: "Mã dự án/ công trình/ sản phẩm",
  },
  {
    id: "F025",
    name: "Tên dự án/công trình/sản phẩm",
    dataType: "text",
    header: "Tên dự án/ công trình/ sản phẩm",
  },
  { id: "F026", name: "Cấp độ", dataType: "text", header: "Cấp độ" },
  { id: "F027", name: "Mã vụ", dataType: "text", header: "Vụ" },
  { id: "F028", name: "Mã hạng mục", dataType: "text", header: "Hạng mục" },
  { id: "F029", name: "Mã vị trí", dataType: "text", header: "Vị trí" },
  { id: "F030", name: "Mã thẻ tai", dataType: "text", header: "Thẻ tai" },
  { id: "F031", name: "Mã vùng", dataType: "text", header: "Vùng" },
  { id: "F032", name: "Hoạt động kinh doanh", dataType: "text", header: "Hoạt động kinh doanh" },
  { id: "F033", name: "Loại vật tư", dataType: "text", header: "Loại vật tư" },
  { id: "F034", name: "Mã vật tư", dataType: "text", header: "Mã vật tư" },
  { id: "F035", name: "Tên vật tư", dataType: "text", header: "Tên vật tư" },
  { id: "F036", name: "Đơn vị tính", dataType: "text", header: "Đvt" },
  { id: "F037", name: "Số lượng", dataType: "number", header: "Số lượng" },
  { id: "F038", name: "Mã kho", dataType: "text", header: "Mã kho" },
  { id: "F039", name: "Mã kho nhập", dataType: "text", header: "Mã kho nhập" },
  { id: "F040", name: "Ghi chú", dataType: "text", header: "Ghi chú" },
  { id: "F041", name: "Số hóa đơn", dataType: "text", header: "Số hóa đơn" },
  { id: "F042", name: "Ngày hóa đơn", dataType: "date", header: "Ngày hóa đơn" },
  { id: "F043", name: "Loại thuế", dataType: "text", header: "Loại thuế" },
  { id: "F044", name: "Loại chứng từ phụ", dataType: "text", header: "Loại chứng từ|Loại" },
  { id: "F045", name: "Tên loại chứng từ phụ", dataType: "text", header: "Loại chứng từ|Tên" },
  { id: "F046", name: "Packing list", dataType: "text", header: "Packing list" },
  { id: "F047", name: "Số tờ khai", dataType: "text", header: "Số tờ khai" },
  { id: "F048", name: "Ngày Invoice", dataType: "date", header: "Ngày Invoice" },
  { id: "F049", name: "Số Invoice", dataType: "text", header: "Số Invoice" },
  { id: "F050", name: "Số hợp đồng mua", dataType: "text", header: "Số hợp đồng mua" },
  { id: "F051", name: "Số hợp đồng bán", dataType: "text", header: "Số hợp đồng bán" },
  {
    id: "F052",
    name: "Là chứng từ giải ngân",
    dataType: "boolean",
    header: "Là chứng từ giải ngân",
  },
  { id: "F053", name: "Hạn thanh toán", dataType: "date", header: "Hạn thanh toán" },
  { id: "F054", name: "Mã sản phẩm BT Nợ", dataType: "text", header: "Mã sản phẩm BT|Nợ" },
  { id: "F055", name: "Mã sản phẩm BT Có", dataType: "text", header: "Mã sản phẩm BT|Có" },
  { id: "F056", name: "Mã tài sản", dataType: "text", header: "Tài sản|Mã" },
  { id: "F057", name: "Tên tài sản", dataType: "text", header: "Tài sản|Tên" },
  { id: "F058", name: "Khế ước vay", dataType: "text", header: "Khế ước vay" },
  { id: "F059", name: "Hợp đồng tiền gửi", dataType: "text", header: "Hợp đồng tiền gửi" },
  { id: "F060", name: "Số tài khoản ngân hàng", dataType: "text", header: "Số TKNH" },
  { id: "F061", name: "Mã ngân hàng", dataType: "text", header: "Mã NH" },
  { id: "F062", name: "Tên ngân hàng", dataType: "text", header: "Tên NH" },
  { id: "F063", name: "Khoản mục dòng tiền", dataType: "text", header: "Khoản mục dòng tiền" },
  {
    id: "F064",
    name: "Khoản mục dòng tiền tài chính",
    dataType: "text",
    header: "Khoản mục dòng tiền tài chính",
  },
  { id: "F065", name: "Mã đơn vị", dataType: "text", header: "Đơn vị|Mã" },
  { id: "F066", name: "Tên đơn vị", dataType: "text", header: "Đơn vị|Tên" },
  { id: "F067", name: "Code chứng từ", dataType: "text", header: "Code chứng từ" },
  { id: "F068", name: "Code dòng", dataType: "text", header: "Code dòng" },
  { id: "F069", name: "Ngày tạo", dataType: "text", header: "Thông tin lập phiếu|Ngày tạo" },
  {
    id: "F070",
    name: "Nhân viên tạo",
    dataType: "text",
    header: "Thông tin lập phiếu|Nhân viên tạo",
  },
  { id: "F071", name: "Người sửa", dataType: "text", header: "Thông tin sửa phiếu|Người sửa" },
  {
    id: "F072",
    name: "Nhân viên sửa",
    dataType: "text",
    header: "Thông tin sửa phiếu|Nhân viên sửa",
  },
  { id: "F073", name: "Mã nhân viên", dataType: "text", header: "Nhân viên" },
  { id: "F074", name: "Tên nhân viên", dataType: "text", header: "Tên nhân viên" },
];

const FIELD_BY_ID = new Map(BRAVO_FIELDS.map((field) => [field.id, field]));

export function bravoField(id: string | null | undefined): BravoField | undefined {
  return id ? FIELD_BY_ID.get(id) : undefined;
}

/** Bravo 8 names and headers without their parent row: proposed, never applied without a person. */
const PROPOSALS: Record<string, string[]> = {
  Ngày: ["F002"],
  Số: ["F003"],
  Nợ: ["F007"],
  Có: ["F008"],
  // Bravo 8 prints the debit side first and the credit side second.
  Tk: ["F007", "F008"],
  "Loại tiền": ["F009"],
  "Khoản mục": ["F021"],
  "Tên khoản mục": ["F022"],
  "Công đoạn giá thành": ["F023"],
  "Hoạt động KD": ["F032"],
  Kho: ["F038"],
  "Mã tài sản / CCDC": ["F056"],
  "Tên tài sản / CCDC": ["F057"],
  "Khế ước vay/cho vay": ["F058"],
  "Ngày giờ tạo": ["F069"],
  "Người tạo": ["F070"],
};

export function normaliseHeader(value: string): string {
  return value
    .replace(/_x000d_/gi, " ")
    .normalize("NFC")
    .toLocaleLowerCase("vi-VN")
    .replace(/\s*([/|])\s*/g, "$1")
    .replace(/\s+/g, " ")
    .trim();
}

const EXACT = new Map<string, string>();
for (const field of BRAVO_FIELDS) {
  EXACT.set(normaliseHeader(field.header), field.id);
  // Files exported by this app carry the canonical names.
  EXACT.set(normaliseHeader(field.name), field.id);
}
for (const id of ["F069", "F070", "F071", "F072"]) {
  const leaf = FIELD_BY_ID.get(id)?.header.split("|")[1];
  if (leaf) EXACT.set(normaliseHeader(leaf), id);
}
const PROPOSED = new Map(
  Object.entries(PROPOSALS).map(([header, ids]) => [normaliseHeader(header), ids]),
);

function headerText(value: RawCell): string {
  return typeof value === "string"
    ? value
        .replace(/_x000D_/gi, " ")
        .replace(/\s+/g, " ")
        .trim()
    : "";
}

/** One name per column. Two header rows are joined as "Tài khoản | Nợ". */
export function readHeaderNames(sheet: RawSheet, shape: HeaderShape): string[] {
  const top = sheet.rows[shape.index] ?? [];
  if (shape.count === 1)
    return top.map((value) =>
      value === null || value === undefined ? "" : headerText(value) || String(value),
    );
  const bottom = sheet.rows[shape.index + 1] ?? [];
  let parent = "";
  return Array.from({ length: Math.max(top.length, bottom.length) }, (_, column) => {
    const above = headerText(top[column]);
    const below = headerText(bottom[column]);
    // A group title sits in the first cell of a merged range; the cells to its right are blank.
    if (above) parent = above;
    if (!below) return above;
    if (!parent || normaliseHeader(parent) === normaliseHeader(below)) return below;
    return `${parent} | ${below}`;
  });
}

export interface FieldMatch {
  fieldId: string;
  /** false: the header is ambiguous, so a person has to confirm the proposal. */
  certain: boolean;
}

export function matchBravoFields(names: string[]): Array<FieldMatch | null> {
  const used = new Set<string>();
  const matches: Array<FieldMatch | null> = names.map((name) => {
    const id = EXACT.get(normaliseHeader(name));
    if (!id || used.has(id)) return null;
    used.add(id);
    return { fieldId: id, certain: true };
  });
  return matches.map((match, index) => {
    if (match) return match;
    // Bravo numbers repeated labels: "Nợ2", "Có3", "Mã9". The number says nothing about the meaning.
    const parts = normaliseHeader(names[index] ?? "")
      .split("|")
      .map((part) => part.replace(/(\p{L})\d{1,2}$/u, "$1"));
    const stem = parts.length === 2 && parts[0] === parts[1] ? (parts[0] ?? "") : parts.join("|");
    const candidates = [EXACT.get(stem), ...(PROPOSED.get(stem) ?? [])];
    const id = candidates.find((candidate) => candidate !== undefined && !used.has(candidate));
    if (!id) return null;
    used.add(id);
    return { fieldId: id, certain: false };
  });
}

const MIN_BRAVO_FIELDS = 15;

/** Labels only: many text cells, and no number under the amount header. */
function isHeaderRow(row: RawCell[] | undefined, amountPosition: number): boolean {
  if (!row || amountPosition < 0) return false;
  const filled = row.filter((value) => value !== null && value !== undefined && value !== "");
  const amount = row[amountPosition];
  return (
    filled.length >= 5 &&
    filled.every((value) => typeof value === "string" && /\p{L}/u.test(value)) &&
    (amount === null || amount === undefined || !/\d/.test(String(amount)))
  );
}

/** Finds the header rows of a Bravo voucher listing, or null when the sheet is something else. */
export function detectBravoHeader(sheet: RawSheet): HeaderShape | null {
  let best: { shape: HeaderShape; score: number } | null = null;
  for (let index = 0; index < Math.min(sheet.rows.length, 30); index += 1) {
    for (const count of [1, 2] as const) {
      const shape = { index, count };
      const columns = matchBravoFields(readHeaderNames(sheet, shape));
      const amountPosition = columns.findIndex((match) => match?.fieldId === "F006");
      // Stopping too early would import the second header row as data.
      if (isHeaderRow(sheet.rows[index + count], amountPosition)) continue;
      const matches = columns.filter((match) => match !== null);
      const score = matches.reduce((sum, match) => sum + (match.certain ? 1 : 0.5), 0);
      if (amountPosition >= 0 && matches.length >= MIN_BRAVO_FIELDS && score > (best?.score ?? 0))
        best = { shape, score };
    }
  }
  return best?.shape ?? null;
}

/** Unknown Bravo columns: codes and numbers of documents stay text even when they are all digits. */
export function isBravoCodeHeader(name: string): boolean {
  const leaf = normaliseHeader(name).split("|").pop() ?? "";
  return /^(mã|tk|số|code)(\s|\d|\(|$)/.test(leaf) && !/^số (lượng|tiền|dư)/.test(leaf);
}

export type SuspectKind = "total" | "note";

/**
 * Rows that are not voucher lines: totals per day or for the whole listing, and footers such as
 * signatures. They are reported, never removed without a decision, because keeping a total counts
 * the money twice and dropping a real line loses it.
 */
export function classifyBravoRow(row: RawCell[], columns: ColumnConfig[]): SuspectKind | null {
  const filled = (id: string) => {
    const column = columns.find((item) => item.fieldId === id);
    const value = column ? row[column.position] : null;
    return value !== null && value !== undefined && String(value).trim() !== "";
  };
  if (!row.some((value) => value !== null && value !== undefined && String(value).trim() !== ""))
    return null;
  if (filled("F003") || filled("F007") || filled("F008")) return null;
  return filled("F006") ? "total" : "note";
}
