// Ready-made Excel workbooks for the Templates tab, built on a new sheet with the same actions the chat
// uses (excelActions.ts): live formulas, number formats, tables, validation lists and charts. Texts
// follow the interface language; formulas use English names, as Office.js expects.

import type { CellValue, ExcelAction } from "../../services/office/excelActions";
import { quoteSheet } from "../../services/office/excelCells";
import { columnLetter } from "../../services/office/excelWorkbook";

type L3 = readonly [uz: string, ru: string, en: string];

export const TEMPLATE_IDS = ["budget", "invoice", "payroll", "inventory", "attendance", "loan", "tasks", "sales"] as const;
export type TemplateId = (typeof TEMPLATE_IDS)[number];

/** Number formats. */
export const MONEY: Record<string, string> = { uz: '#,##0 "soʻm"', ru: '#,##0 "сум"', en: '#,##0 "UZS"' };
const MONEY_HIDE0: Record<string, string> = { uz: '#,##0 "soʻm";-#,##0 "soʻm";""', ru: '#,##0 "сум";-#,##0 "сум";""', en: '#,##0 "UZS";-#,##0 "UZS";""' };
const DATE = "dd.mm.yyyy";
const HEAD = { font: { bold: true, color: "#FFFFFF" }, fill: "#1F4E78", align: "center" as const, valign: "middle" as const, wrap: true };
const INPUT = "#FFF2CC";

export interface TemplateInfo {
  id: TemplateId;
  name: L3;
  desc: L3;
  /** The sheet name in each language. */
  sheet: L3;
}

export const TEMPLATES: readonly TemplateInfo[] = [
  { id: "budget", name: ["Oylik budjet", "Месячный бюджет", "Monthly budget"], sheet: ["Budjet", "Бюджет", "Budget"],
    desc: ["Daromad va xarajatlar: reja, haqiqiy, farq, qoldiq va diagramma.", "Доходы и расходы: план, факт, разница, остаток и диаграмма.", "Income and spending: plan, actual, difference, balance and a chart."] },
  { id: "invoice", name: ["Hisob-faktura", "Счёт-фактура", "Invoice"], sheet: ["Hisob-faktura", "Счёт-фактура", "Invoice"],
    desc: ["Tovarlar, miqdor × narx, QQS 12% va jami summa avtomatik.", "Товары, количество × цена, НДС 12% и итог автоматически.", "Items, quantity × price, 12% VAT and totals, calculated."] },
  { id: "payroll", name: ["Ish haqi vedomosti", "Ведомость зарплаты", "Payroll"], sheet: ["Ish haqi", "Зарплата", "Payroll"],
    desc: ["Oklad, ishlagan kun, mukofot, daromad soligʻi va qoʻlga tegadigan summa.", "Оклад, отработанные дни, премия, НДФЛ и сумма к выдаче.", "Salary, days worked, bonus, income tax and net pay."] },
  { id: "inventory", name: ["Ombor hisobi", "Складской учёт", "Inventory"], sheet: ["Ombor", "Склад", "Inventory"],
    desc: ["Kirim, chiqim, qoldiq, summa; kam qolgan tovar qizil bilan.", "Приход, расход, остаток, сумма; мало осталось — красным.", "In, out, stock and value; low stock marked red."] },
  { id: "attendance", name: ["Davomat tabeli", "Табель учёта", "Attendance sheet"], sheet: ["Tabel", "Табель", "Attendance"],
    desc: ["Oyning 31 kuni, belgilar roʻyxati va kelgan kunlar hisobi.", "31 день месяца, список отметок и подсчёт дней.", "31 days, a list of marks, and days present counted."] },
  { id: "loan", name: ["Kredit kalkulyatori", "Кредитный калькулятор", "Loan calculator"], sheet: ["Kredit", "Кредит", "Loan"],
    desc: ["Oylik toʻlov (annuitet) va oyma-oy toʻlov jadvali.", "Ежемесячный платёж (аннуитет) и график по месяцам.", "Monthly payment (annuity) and a month-by-month schedule."] },
  { id: "tasks", name: ["Vazifalar nazorati", "Контроль задач", "Task tracker"], sheet: ["Vazifalar", "Задачи", "Tasks"],
    desc: ["Masʼul, muddat, holat; kechikkanlar avtomatik belgilanadi.", "Ответственный, срок, статус; просроченные выделяются.", "Owner, deadline, status; overdue tasks highlighted."] },
  { id: "sales", name: ["Savdo hisoboti", "Отчёт о продажах", "Sales report"], sheet: ["Savdo", "Продажи", "Sales"],
    desc: ["Sotuvlar jadvali, jami, oʻrtacha va mahsulotlar boʻyicha diagramma.", "Таблица продаж, итоги, среднее и диаграмма по товарам.", "A sales table, totals, average and a chart by product."] },
];

const at = (l: L3, lang: string) => l[lang === "ru" ? 1 : lang === "en" ? 2 : 0];

/** The actions that build a template on a new sheet named `sheet`. */
export function templateActions(id: TemplateId, lang: string, sheet: string): ExcelAction[] {
  const T = (uz: string, ru: string, en: string) => at([uz, ru, en], lang);
  const R = (range: string) => `${quoteSheet(sheet)}!${range}`;
  const money = MONEY[lang] ?? (MONEY.uz as string);
  const money0 = MONEY_HIDE0[lang] ?? (MONEY_HIDE0.uz as string);
  const start: ExcelAction[] = [
    { tool: "manage_sheet", action: "add", sheet },
    { tool: "manage_sheet", action: "activate", sheet },
  ];
  const write = (range: string, values: CellValue[][]): ExcelAction => ({ tool: "write_cells", range: R(range), values });
  const title = (text: string, span: string): ExcelAction[] => [
    write("A1", [[text]]),
    { tool: "format_cells", range: R(span), font: { bold: true, size: 16, color: "#1F4E78" } },
  ];

  switch (id) {
    case "budget": {
      const income = [T("Ish haqi", "Зарплата", "Salary"), T("Qoʻshimcha daromad", "Подработка", "Side income"), T("Boshqa", "Прочее", "Other")];
      const spend = [
        T("Uy-joy / ijara", "Жильё / аренда", "Housing / rent"), T("Kommunal xizmatlar", "Коммунальные услуги", "Utilities"),
        T("Oziq-ovqat", "Продукты", "Groceries"), T("Transport", "Транспорт", "Transport"),
        T("Aloqa va internet", "Связь и интернет", "Phone & internet"), T("Taʼlim", "Образование", "Education"),
        T("Sogʻliq", "Здоровье", "Health"), T("Kiyim", "Одежда", "Clothes"), T("Dam olish", "Отдых", "Leisure"), T("Boshqa", "Прочее", "Other"),
      ];
      const plan = [T("Reja", "План", "Plan"), T("Haqiqiy", "Факт", "Actual"), T("Farq", "Разница", "Difference")];
      const incomeRows = income.map((n, i) => [n, [8_000_000, 2_000_000, 500_000][i] as number, null, `=C${5 + i}-B${5 + i}`]);
      const spendRows = spend.map((n, i) => [n, [3_000_000, 800_000, 2_500_000, 600_000, 200_000, 500_000, 300_000, 500_000, 600_000, 400_000][i] as number, null, `=B${11 + i}-C${11 + i}`]);
      return [
        ...start,
        ...title(T("Oylik budjet", "Месячный бюджет", "Monthly budget"), "A1"),
        write("A2", [[T("Oy:", "Месяц:", "Month:"), "=TODAY()"]]),
        { tool: "format_cells", range: R("B2"), number_format: "mmmm yyyy", align: "left" },
        write("A4", [[T("Daromad", "Доходы", "Income"), ...plan], ...incomeRows, [T("Jami daromad", "Итого доходы", "Total income"), "=SUM(B5:B7)", "=SUM(C5:C7)", "=C8-B8"]]),
        write("A10", [[T("Xarajat", "Расходы", "Spending"), ...plan], ...spendRows, [T("Jami xarajat", "Итого расходы", "Total spending"), "=SUM(B11:B20)", "=SUM(C11:C20)", "=B21-C21"]]),
        write("A23", [[T("Qoldiq", "Остаток", "Balance"), "=B8-B21", "=C8-C21"]]),
        { tool: "format_cells", range: R("A4:D4"), ...HEAD },
        { tool: "format_cells", range: R("A10:D10"), ...HEAD },
        { tool: "format_cells", range: R("B5:D23"), number_format: money },
        { tool: "format_cells", range: R("C5:C7"), fill: INPUT },
        { tool: "format_cells", range: R("C11:C20"), fill: INPUT },
        { tool: "format_cells", range: R("A8:D8"), font: { bold: true }, fill: "#E7EEF7" },
        { tool: "format_cells", range: R("A21:D21"), font: { bold: true }, fill: "#E7EEF7" },
        { tool: "format_cells", range: R("A23:C23"), font: { bold: true, size: 12 }, fill: "#E2EFDA" },
        { tool: "set_borders", range: R("A4:D8"), where: "all", style: "thin", color: "#BFBFBF" },
        { tool: "set_borders", range: R("A10:D21"), where: "all", style: "thin", color: "#BFBFBF" },
        { tool: "conditional_format", range: R("D11:D21"), type: "cell_value", operator: "less", value: 0, style: { font_color: "#C00000", fill: "#FFC7CE" } },
        { tool: "rows_columns", range: R("A:A"), column_width: 24 },
        { tool: "rows_columns", range: R("B:D"), column_width: 16 },
        { tool: "create_chart", source: R("A10:C20"), type: "bar", position: R("F4"), title: T("Reja va haqiqiy xarajat", "План и факт расходов", "Planned vs actual spending"), legend: "bottom", width_cm: 16, height_cm: 10 },
        { tool: "select_range", range: R("C5") },
      ];
    }

    case "invoice": {
      const rows = Array.from({ length: 10 }, (_, i) => {
        const r = 8 + i;
        const sample: CellValue[] = i === 0 ? [T("Mahsulot nomi", "Наименование товара", "Item name"), T("dona", "шт.", "pcs"), 2, 150_000]
          : i === 1 ? [T("Xizmat", "Услуга", "Service"), T("soat", "час", "hour"), 5, 80_000] : [null, null, null, null];
        return [`=IF(B${r}="","",ROW()-7)`, ...sample, `=D${r}*E${r}`, `=ROUND(F${r}*$H$5,0)`, `=F${r}+G${r}`];
      });
      return [
        ...start,
        ...title(T("HISOB-FAKTURA", "СЧЁТ-ФАКТУРА", "INVOICE"), "A1"),
        write("A2", [["№", "'001", T("Sana:", "Дата:", "Date:"), "=TODAY()"]]),
        { tool: "format_cells", range: R("D2"), number_format: DATE, align: "left" },
        write("A3", [[T("Sotuvchi:", "Продавец:", "Seller:"), T("Kompaniya nomi, STIR, manzil", "Название, ИНН, адрес", "Company, tax ID, address")]]),
        write("A4", [[T("Xaridor:", "Покупатель:", "Buyer:"), T("Kompaniya nomi, STIR, manzil", "Название, ИНН, адрес", "Company, tax ID, address")]]),
        write("G5", [[T("QQS stavkasi", "Ставка НДС", "VAT rate"), 0.12]]),
        { tool: "format_cells", range: R("H5"), number_format: "0%", fill: INPUT },
        { tool: "format_cells", range: R("A2:A4"), font: { bold: true } },
        { tool: "format_cells", range: R("B3:B4"), fill: INPUT },
        write("A7", [["№", T("Tovar / xizmat", "Товар / услуга", "Item / service"), T("Oʻlchov", "Ед. изм.", "Unit"), T("Miqdor", "Кол-во", "Qty"),
          T("Narx", "Цена", "Price"), T("Summa", "Сумма", "Amount"), T("QQS", "НДС", "VAT"), T("Jami", "Всего", "Total")], ...rows,
        [null, null, null, null, T("Jami:", "Итого:", "Total:"), "=SUM(F8:F17)", "=SUM(G8:G17)", "=SUM(H8:H17)"]]),
        { tool: "format_cells", range: R("A7:H7"), ...HEAD },
        { tool: "format_cells", range: R("E8:H18"), number_format: money0 },
        { tool: "format_cells", range: R("B8:E17"), fill: INPUT },
        { tool: "format_cells", range: R("E18:H18"), font: { bold: true }, fill: "#E7EEF7" },
        { tool: "set_borders", range: R("A7:H18"), where: "all", style: "thin", color: "#808080" },
        write("A21", [[T("Rahbar: ____________________", "Руководитель: ____________________", "Director: ____________________")]]),
        write("A23", [[T("Bosh hisobchi: ____________________", "Главный бухгалтер: ____________________", "Chief accountant: ____________________")]]),
        write("E21", [[T("Qabul qildi: ____________________", "Получил: ____________________", "Received by: ____________________")]]),
        { tool: "rows_columns", range: R("A:A"), column_width: 6 },
        { tool: "rows_columns", range: R("B:B"), column_width: 34 },
        { tool: "rows_columns", range: R("C:E"), column_width: 11 },
        { tool: "rows_columns", range: R("F:H"), column_width: 16 },
        { tool: "page_layout", sheet, orientation: "portrait", paper: "a4", fit_width: 1, fit_height: 1, center_horizontally: true },
        { tool: "select_range", range: R("B8") },
      ];
    }

    case "payroll": {
      const names = [T("Aliyev Akmal", "Алиев Акмал", "Akmal Aliyev"), T("Karimova Dilnoza", "Каримова Дилноза", "Dilnoza Karimova"), T("Rahimov Sardor", "Рахимов Сардор", "Sardor Rahimov")];
      const posts = [T("Direktor", "Директор", "Director"), T("Hisobchi", "Бухгалтер", "Accountant"), T("Menejer", "Менеджер", "Manager")];
      // Columns: № | Name | Position | Salary | Days | Bonus | Accrued | Gross | Tax | Net. D2: working days, F2: tax rate.
      const rows = Array.from({ length: 12 }, (_, i): CellValue[] => {
        const r = 5 + i;
        const sample: CellValue[] = i < 3
          ? [names[i] as string, posts[i] as string, [12_000_000, 8_000_000, 7_000_000][i] as number, 22, i === 2 ? 500_000 : null]
          : [null, null, null, null, null];
        return [`=IF(B${r}="","",ROW()-4)`, ...sample, `=IF(D${r}="","",ROUND(D${r}/$D$2*E${r},0))`, `=IF(D${r}="","",G${r}+N(F${r}))`,
          `=IF(D${r}="","",ROUND(H${r}*$F$2,0))`, `=IF(D${r}="","",H${r}-I${r})`];
      });
      return [
        ...start,
        ...title(T("Ish haqi vedomosti", "Ведомость начисления зарплаты", "Payroll"), "A1"),
        write("A2", [[T("Oy:", "Месяц:", "Month:"), "=TODAY()", T("Ish kunlari:", "Рабочих дней:", "Working days:"), 22, T("Soliq:", "Налог:", "Tax rate:"), 0.12]]),
        { tool: "format_cells", range: R("B2"), number_format: "mmmm yyyy", align: "left" },
        { tool: "format_cells", range: R("D2"), fill: INPUT },
        { tool: "format_cells", range: R("F2"), number_format: "0%", fill: INPUT },
        write("A4", [["№", T("F.I.Sh.", "Ф.И.О.", "Name"), T("Lavozim", "Должность", "Position"), T("Oklad", "Оклад", "Salary"),
          T("Ishlagan kun", "Отработано дней", "Days worked"), T("Mukofot", "Премия", "Bonus"), T("Hisoblangan", "Начислено", "Accrued"),
          T("Jami hisoblangan", "Всего начислено", "Gross pay"), T("Daromad soligʻi", "НДФЛ", "Income tax"), T("Qoʻlga tegadi", "К выдаче", "Net pay")], ...rows,
        [null, T("Jami", "Итого", "Total"), null, "=SUM(D5:D16)", null, "=SUM(F5:F16)", "=SUM(G5:G16)", "=SUM(H5:H16)", "=SUM(I5:I16)", "=SUM(J5:J16)"]]),
        { tool: "format_cells", range: R("A4:J4"), ...HEAD },
        { tool: "format_cells", range: R("D5:D17"), number_format: money0 },
        { tool: "format_cells", range: R("F5:J17"), number_format: money0 },
        { tool: "format_cells", range: R("B5:F16"), fill: INPUT },
        { tool: "format_cells", range: R("A17:J17"), font: { bold: true }, fill: "#E7EEF7" },
        { tool: "set_borders", range: R("A4:J17"), where: "all", style: "thin", color: "#BFBFBF" },
        { tool: "rows_columns", range: R("A:A"), column_width: 5 },
        { tool: "rows_columns", range: R("B:B"), column_width: 26 },
        { tool: "rows_columns", range: R("C:C"), column_width: 16 },
        { tool: "rows_columns", range: R("D:J"), column_width: 15 },
        { tool: "rows_columns", range: R("4:4"), row_height: 32 },
        { tool: "freeze_panes", sheet, rows: 4, columns: 2 },
        { tool: "page_layout", sheet, orientation: "landscape", paper: "a4", fit_width: 1 },
        { tool: "select_range", range: R("B5") },
      ];
    }

    case "inventory": {
      const need = T("Buyurtma berish", "Заказать", "Reorder");
      const ok = T("Yetarli", "Достаточно", "OK");
      const items: CellValue[][] = [
        ["'0001", T("Qogʻoz A4", "Бумага A4", "A4 paper"), T("pachka", "пачка", "pack"), 40, 100, 85, null, 55_000, null, 20],
        ["'0002", T("Ruchka", "Ручка", "Pen"), T("dona", "шт.", "pcs"), 200, 0, 150, null, 3_000, null, 100],
        ["'0003", T("Papka", "Папка", "Folder"), T("dona", "шт.", "pcs"), 60, 50, 30, null, 12_000, null, 30],
        ["'0004", T("Toner", "Тонер", "Toner"), T("dona", "шт.", "pcs"), 5, 2, 4, null, 450_000, null, 3],
        ["'0005", T("Stepler", "Степлер", "Stapler"), T("dona", "шт.", "pcs"), 10, 0, 2, null, 35_000, null, 5],
      ];
      return [
        ...start,
        ...title(T("Ombor hisobi", "Складской учёт", "Inventory"), "A1"),
        write("A3", [[T("Kod", "Код", "Code"), T("Tovar", "Товар", "Item"), T("Oʻlchov", "Ед.", "Unit"), T("Boshlangʻich qoldiq", "Нач. остаток", "Opening"),
          T("Kirim", "Приход", "In"), T("Chiqim", "Расход", "Out"), T("Qoldiq", "Остаток", "Stock"), T("Narx", "Цена", "Price"),
          T("Summa", "Сумма", "Value"), T("Min. zaxira", "Мин. запас", "Min. stock"), T("Holat", "Статус", "Status")], ...items]),
        { tool: "create_table", range: R("A3:K8"), has_headers: true, style: "TableStyleMedium2" },
        { tool: "fill_formula", range: R("G4:G8"), formula: "=D4+E4-F4" },
        { tool: "fill_formula", range: R("I4:I8"), formula: "=G4*H4" },
        { tool: "fill_formula", range: R("K4:K8"), formula: `=IF(G4<=J4,"${need}","${ok}")` },
        { tool: "format_cells", range: R("H4:I8"), number_format: money },
        { tool: "format_cells", range: R("D4:G8"), number_format: "#,##0" },
        { tool: "conditional_format", range: R("K4:K200"), type: "text_contains", text: need, style: { fill: "#FFC7CE", font_color: "#9C0006", bold: true } },
        { tool: "conditional_format", range: R("K4:K200"), type: "text_contains", text: ok, style: { fill: "#C6EFCE", font_color: "#006100" } },
        write("H10", [[T("Ombor summasi:", "Стоимость склада:", "Stock value:"), "=SUM(I4:I8)"]]),
        { tool: "format_cells", range: R("H10:I10"), font: { bold: true }, number_format: money },
        { tool: "rows_columns", range: R("A3:K8"), autofit: "columns" },
        { tool: "rows_columns", range: R("B:B"), column_width: 24 },
        { tool: "freeze_panes", sheet, rows: 3, columns: 0 },
        { tool: "select_range", range: R("A9") },
      ];
    }

    case "attendance": {
      const days = Array.from({ length: 31 }, (_, i) => i + 1);
      const last = columnLetter(1 + 31); // AG: day 31
      const present = columnLetter(33);
      const absent = columnLetter(34);
      const rows = Array.from({ length: 15 }, (_, i) => {
        const r = 5 + i;
        return [`=IF(B${r}="","",ROW()-4)`, i === 0 ? T("Aliyev Akmal", "Алиев Акмал", "Akmal Aliyev") : null, ...days.map(() => null),
          `=IF(B${r}="","",COUNTIF(C${r}:${last}${r},"+"))`, `=IF(B${r}="","",COUNTIF(C${r}:${last}${r},"-"))`];
      });
      return [
        ...start,
        ...title(T("Davomat tabeli", "Табель учёта рабочего времени", "Attendance sheet"), "A1"),
        write("A2", [[T("Oy:", "Месяц:", "Month:"), "=TODAY()"]]),
        { tool: "format_cells", range: R("B2"), number_format: "mmmm yyyy", align: "left" },
        write("D2", [[T("Belgilar:  + keldi   − kelmadi   B betob   T taʼtil   X xizmat safari", "Отметки:  + явка   − неявка   Б болезнь   О отпуск   К командировка", "Marks:  + present   − absent   S sick   V vacation   B business trip")]]),
        { tool: "format_cells", range: R("D2"), font: { italic: true, color: "#595959" } },
        write("A4", [["№", T("F.I.Sh.", "Ф.И.О.", "Name"), ...days, T("Keldi", "Явка", "Present"), T("Kelmadi", "Неявка", "Absent")], ...rows]),
        { tool: "format_cells", range: R(`A4:${absent}4`), ...HEAD },
        { tool: "format_cells", range: R(`C5:${last}19`), align: "center" },
        { tool: "data_validation", range: R(`C5:${last}19`), type: "list",
          list: lang === "ru" ? ["+", "-", "Б", "О", "К"] : lang === "en" ? ["+", "-", "S", "V", "B"] : ["+", "-", "B", "T", "X"],
          error_message: T("Roʻyxatdagi belgini tanlang", "Выберите отметку из списка", "Pick a mark from the list") },
        { tool: "conditional_format", range: R(`C5:${last}19`), type: "cell_value", operator: "equal", value: "-", style: { fill: "#FFC7CE", font_color: "#9C0006" } },
        { tool: "conditional_format", range: R(`C5:${last}19`), type: "cell_value", operator: "equal", value: "+", style: { fill: "#C6EFCE", font_color: "#006100" } },
        { tool: "format_cells", range: R(`${present}5:${absent}19`), font: { bold: true }, align: "center" },
        { tool: "set_borders", range: R(`A4:${absent}19`), where: "all", style: "thin", color: "#BFBFBF" },
        { tool: "rows_columns", range: R("A:A"), column_width: 4 },
        { tool: "rows_columns", range: R("B:B"), column_width: 24 },
        { tool: "rows_columns", range: R(`C:${last}`), column_width: 3.6 },
        { tool: "rows_columns", range: R(`${present}:${absent}`), column_width: 9 },
        { tool: "freeze_panes", sheet, rows: 4, columns: 2 },
        { tool: "page_layout", sheet, orientation: "landscape", paper: "a4", fit_width: 1 },
        { tool: "select_range", range: R("B6") },
      ];
    }

    case "loan": {
      const months = 120;
      const end = 10 + months;
      return [
        ...start,
        ...title(T("Kredit kalkulyatori", "Кредитный калькулятор", "Loan calculator"), "A1"),
        write("A3", [
          [T("Kredit summasi", "Сумма кредита", "Loan amount"), 50_000_000],
          [T("Yillik foiz stavkasi", "Годовая ставка", "Yearly rate"), 0.24],
          [T("Muddat (oy)", "Срок (мес.)", "Term (months)"), 24],
          [T("Oylik toʻlov", "Ежемесячный платёж", "Monthly payment"), "=PMT(B4/12,B5,-B3)"],
          [T("Jami toʻlov", "Всего выплат", "Total paid"), "=B6*B5"],
          [T("Foiz uchun ortiqcha", "Переплата", "Interest paid"), "=B7-B3"],
        ]),
        { tool: "format_cells", range: R("B3:B5"), fill: INPUT, font: { bold: true } },
        { tool: "format_cells", range: R("B3"), number_format: money },
        { tool: "format_cells", range: R("B4"), number_format: "0.0%" },
        { tool: "format_cells", range: R("B6:B8"), number_format: money, font: { bold: true } },
        { tool: "format_cells", range: R("A6:B6"), fill: "#E2EFDA" },
        { tool: "set_borders", range: R("A3:B8"), where: "all", style: "thin", color: "#BFBFBF" },
        { tool: "data_validation", range: R("B5"), type: "whole_number", operator: "between", min: 1, max: months,
          error_message: T(`1 dan ${months} oygacha`, `От 1 до ${months} месяцев`, `1 to ${months} months`) },
        write("A10", [[T("Oy", "Месяц", "Month"), T("Toʻlov", "Платёж", "Payment"), T("Foiz", "Проценты", "Interest"), T("Asosiy qarz", "Основной долг", "Principal"), T("Qoldiq", "Остаток", "Balance")]]),
        { tool: "format_cells", range: R("A10:E10"), ...HEAD },
        { tool: "fill_formula", range: R(`A11:A${end}`), formula: "=IF(ROW()-10<=$B$5,ROW()-10,\"\")" },
        { tool: "fill_formula", range: R(`B11:B${end}`), formula: "=IF(A11=\"\",\"\",$B$6)" },
        { tool: "fill_formula", range: R(`C11:C${end}`), formula: "=IF(A11=\"\",\"\",IPMT($B$4/12,A11,$B$5,-$B$3))" },
        { tool: "fill_formula", range: R(`D11:D${end}`), formula: "=IF(A11=\"\",\"\",PPMT($B$4/12,A11,$B$5,-$B$3))" },
        { tool: "fill_formula", range: R(`E11:E${end}`), formula: "=IF(A11=\"\",\"\",MAX(0,$B$3-SUM($D$11:D11)))" },
        { tool: "format_cells", range: R(`B11:E${end}`), number_format: money },
        { tool: "format_cells", range: R(`A11:A${end}`), align: "center" },
        { tool: "conditional_format", range: R(`A11:E${end}`), type: "formula", formula: "=AND($A11<>\"\",MOD($A11,2)=0)", style: { fill: "#F2F2F2" } },
        { tool: "rows_columns", range: R("A:A"), column_width: 24 },
        { tool: "rows_columns", range: R("B:E"), column_width: 17 },
        { tool: "freeze_panes", sheet, rows: 10, columns: 0 },
        { tool: "select_range", range: R("B3") },
      ];
    }

    case "tasks": {
      const statuses = [T("Yangi", "Новая", "New"), T("Jarayonda", "В работе", "In progress"), T("Bajarildi", "Выполнена", "Done"), T("Toʻxtatildi", "Отложена", "On hold")];
      const done = statuses[2] as string;
      const prio = [T("Yuqori", "Высокий", "High"), T("Oʻrta", "Средний", "Medium"), T("Past", "Низкий", "Low")];
      const rows: CellValue[][] = [
        [1, T("Hisobotni tayyorlash", "Подготовить отчёт", "Prepare the report"), T("Aliyev A.", "Алиев А.", "A. Aliyev"), "=TODAY()-5", "=TODAY()+2", statuses[1] as string, prio[0] as string, null],
        [2, T("Shartnomani imzolash", "Подписать договор", "Sign the contract"), T("Karimova D.", "Каримова Д.", "D. Karimova"), "=TODAY()-10", "=TODAY()-1", statuses[0] as string, prio[1] as string, null],
        [3, T("Saytni yangilash", "Обновить сайт", "Update the website"), T("Rahimov S.", "Рахимов С.", "S. Rahimov"), "=TODAY()-20", "=TODAY()-3", done, prio[2] as string, null],
      ];
      return [
        ...start,
        ...title(T("Vazifalar nazorati", "Контроль задач", "Task tracker"), "A1"),
        write("A3", [["№", T("Vazifa", "Задача", "Task"), T("Masʼul", "Ответственный", "Owner"), T("Boshlanish", "Начало", "Start"),
          T("Muddat", "Срок", "Deadline"), T("Holat", "Статус", "Status"), T("Muhimlik", "Приоритет", "Priority"), T("Izoh", "Комментарий", "Notes"), T("Qolgan kun", "Осталось дней", "Days left")],
        ...rows.map((r, i) => [...r, `=IF(OR(F${4 + i}="${done}",E${4 + i}=""),"",E${4 + i}-TODAY())`])]),
        { tool: "create_table", range: R("A3:I6"), has_headers: true, style: "TableStyleLight9" },
        { tool: "format_cells", range: R("D4:E200"), number_format: DATE },
        { tool: "format_cells", range: R("I4:I200"), number_format: "0", align: "center" },
        { tool: "data_validation", range: R("F4:F200"), type: "list", list: statuses },
        { tool: "data_validation", range: R("G4:G200"), type: "list", list: prio },
        { tool: "conditional_format", range: R("A4:I200"), type: "formula", formula: `=AND($E4<>"",$F4<>"${done}",$E4<TODAY())`, style: { fill: "#FFC7CE", font_color: "#9C0006" } },
        { tool: "conditional_format", range: R("F4:F200"), type: "text_contains", text: done, style: { fill: "#C6EFCE", font_color: "#006100" } },
        { tool: "rows_columns", range: R("A:A"), column_width: 5 },
        { tool: "rows_columns", range: R("B:B"), column_width: 34 },
        { tool: "rows_columns", range: R("C:G"), column_width: 15 },
        { tool: "rows_columns", range: R("H:H"), column_width: 28 },
        { tool: "rows_columns", range: R("I:I"), column_width: 12 },
        { tool: "freeze_panes", sheet, rows: 3, columns: 0 },
        { tool: "select_range", range: R("B7") },
      ];
    }

    case "sales": {
      const products = [T("Choy", "Чай", "Tea"), T("Qahva", "Кофе", "Coffee"), T("Shakar", "Сахар", "Sugar"), T("Un", "Мука", "Flour")];
      const regions = [T("Toshkent", "Ташкент", "Tashkent"), T("Samarqand", "Самарканд", "Samarkand"), T("Buxoro", "Бухара", "Bukhara")];
      const rows: CellValue[][] = Array.from({ length: 12 }, (_, i) => [
        `=TODAY()-${30 - i * 2}`, products[i % 4] as string, regions[i % 3] as string, 5 + ((i * 7) % 20), [25_000, 60_000, 14_000, 9_000][i % 4] as number, null,
      ]);
      const end = 4 + rows.length - 1;
      return [
        ...start,
        ...title(T("Savdo hisoboti", "Отчёт о продажах", "Sales report"), "A1"),
        write("A3", [[T("Sana", "Дата", "Date"), T("Mahsulot", "Товар", "Product"), T("Hudud", "Регион", "Region"), T("Miqdor", "Кол-во", "Qty"), T("Narx", "Цена", "Price"), T("Summa", "Сумма", "Amount")], ...rows]),
        { tool: "create_table", range: R(`A3:F${end}`), has_headers: true, style: "TableStyleMedium9" },
        { tool: "fill_formula", range: R(`F4:F${end}`), formula: "=D4*E4" },
        { tool: "format_cells", range: R(`A4:A${end}`), number_format: DATE },
        { tool: "format_cells", range: R(`E4:F${end}`), number_format: money },
        write("H3", [[T("Koʻrsatkich", "Показатель", "Measure"), T("Qiymat", "Значение", "Value")],
          [T("Jami savdo", "Всего продаж", "Total sales"), `=SUM(F4:F${end})`],
          [T("Oʻrtacha chek", "Средний чек", "Average sale"), `=AVERAGE(F4:F${end})`],
          [T("Eng katta savdo", "Крупнейшая продажа", "Largest sale"), `=MAX(F4:F${end})`],
          [T("Sotilgan dona", "Продано шт.", "Units sold"), `=SUM(D4:D${end})`]]),
        { tool: "format_cells", range: R("H3:I3"), ...HEAD },
        { tool: "format_cells", range: R("I4:I6"), number_format: money, font: { bold: true } },
        { tool: "format_cells", range: R("I7"), number_format: "#,##0", font: { bold: true } },
        { tool: "set_borders", range: R("H3:I7"), where: "all", style: "thin", color: "#BFBFBF" },
        write("H9", [[T("Mahsulot", "Товар", "Product"), T("Summa", "Сумма", "Amount")],
          ...products.map((p, i) => [p, `=SUMIFS($F$4:$F$${end},$B$4:$B$${end},H${10 + i})`])]),
        { tool: "format_cells", range: R("H9:I9"), ...HEAD },
        { tool: "format_cells", range: R("I10:I13"), number_format: money },
        { tool: "set_borders", range: R("H9:I13"), where: "all", style: "thin", color: "#BFBFBF" },
        { tool: "create_chart", source: R("H9:I13"), type: "column", position: R("K3"), title: T("Mahsulotlar boʻyicha savdo", "Продажи по товарам", "Sales by product"), legend: "none", data_labels: false, width_cm: 15, height_cm: 8 },
        { tool: "rows_columns", range: R("A:F"), column_width: 14 },
        { tool: "rows_columns", range: R("H:H"), column_width: 20 },
        { tool: "rows_columns", range: R("I:I"), column_width: 16 },
        { tool: "freeze_panes", sheet, rows: 3, columns: 0 },
        { tool: "select_range", range: R(`A${end + 1}`) },
      ];
    }
  }
}

/** A sheet name that is not taken yet: "Budjet", then "Budjet (2)"… */
export function freeSheetName(base: string, taken: readonly string[]): string {
  // An array, not a Set: Internet Explorer 11 (the Office 2016 pane, src/legacy) ignores new Set(list).
  const lower = taken.map((n) => n.toLowerCase());
  if (lower.indexOf(base.toLowerCase()) < 0) return base;
  for (let i = 2; ; i++) {
    const name = `${base} (${i})`;
    if (lower.indexOf(name.toLowerCase()) < 0) return name;
  }
}

export const templateSheet = (t: TemplateInfo, lang: string) => at(t.sheet, lang);
export const templateName = (t: TemplateInfo, lang: string) => at(t.name, lang);
export const templateDesc = (t: TemplateInfo, lang: string) => at(t.desc, lang);
