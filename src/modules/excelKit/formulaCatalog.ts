// The Excel functions of the Formulas tab: what each does, its arguments, and how a formula is built
// from what the user typed into the argument fields. Texts are [uz, ru, en]; formulas always use the
// English function names and commas, which is what Office.js expects in every Excel language.

import { propRegex } from "../transliteration/alifbo";

export type Lang = "uz" | "ru" | "en";
type L3 = readonly [uz: string, ru: string, en: string];

export const pick = (l: L3, lang: string): string => l[lang === "ru" ? 1 : lang === "en" ? 2 : 0];

export const CATEGORIES = ["popular", "math", "stat", "logic", "lookup", "text", "date", "finance", "info"] as const;
export type Category = (typeof CATEGORIES)[number];

export const CATEGORY_LABEL: Record<Category, L3> = {
  popular: ["Kerakli", "Популярные", "Popular"],
  math: ["Matematika", "Математика", "Math"],
  stat: ["Statistika", "Статистика", "Statistics"],
  logic: ["Mantiqiy", "Логические", "Logical"],
  lookup: ["Qidiruv", "Поиск", "Lookup"],
  text: ["Matn", "Текст", "Text"],
  date: ["Sana va vaqt", "Дата и время", "Date & time"],
  finance: ["Moliya", "Финансы", "Finance"],
  info: ["Tekşiruv", "Проверка", "Information"],
};

/**
 * How an argument is written into the formula: a "text" or "criteria" argument that the user typed
 * as plain words is put in quotes; ranges, numbers, names and formulas go in as typed.
 */
export type ArgKind = "range" | "value" | "number" | "text" | "criteria" | "bool";

export interface FnArg {
  id: keyof typeof ARG;
  kind: ArgKind;
  optional?: boolean;
  /** number1, number2…: the field can be repeated. */
  repeat?: boolean;
}

export interface FnDef {
  name: string;
  cat: Exclude<Category, "popular">;
  args: FnArg[];
  desc: L3;
  /** A worked example. */
  example: string;
  /** Excel 2019+ ("2019") or Microsoft 365 / Excel 2021+ ("365") only. */
  since?: "2019" | "365";
}

/** Argument names, shown in the syntax line and as field labels. */
export const ARG = {
  number: ["son", "число", "number"],
  range: ["diapazon", "диапазон", "range"],
  criteria: ["şart", "условие", "criteria"],
  sumRange: ["yiğindi_diapazoni", "диапазон_суммирования", "sum_range"],
  avgRange: ["örtaça_diapazoni", "диапазон_усреднения", "average_range"],
  maxRange: ["max_diapazoni", "макс_диапазон", "max_range"],
  minRange: ["min_diapazoni", "мин_диапазон", "min_range"],
  criteriaRange: ["şart_diapazoni", "диапазон_условия", "criteria_range"],
  array: ["massiv", "массив", "array"],
  digits: ["xonalar_soni", "число_разрядов", "num_digits"],
  divisor: ["bölueçi", "делитель", "divisor"],
  power: ["daraja", "степень", "power"],
  fnNum: ["funksiya_raqami", "номер_функции", "function_num"],
  bottom: ["quyi", "нижн_граница", "bottom"],
  top: ["yuqori", "верхн_граница", "top"],
  significance: ["karrali", "точность", "significance"],
  k: ["örin_k", "k", "k"],
  ref: ["havola", "ссылка", "ref"],
  order: ["tartib", "порядок", "order"],
  test: ["şart", "лог_выражение", "logical_test"],
  ifTrue: ["rost_bölsa", "значение_если_истина", "value_if_true"],
  ifFalse: ["yolğon_bölsa", "значение_если_ложь", "value_if_false"],
  logical: ["mantiqiy", "логическое", "logical"],
  value: ["qiymat", "значение", "value"],
  valueIfError: ["xato_bölsa", "значение_если_ошибка", "value_if_error"],
  valueIfNa: ["topilmasa", "значение_если_НД", "value_if_na"],
  expression: ["ifoda", "выражение", "expression"],
  match: ["moslik", "значение", "value"],
  result: ["natija", "результат", "result"],
  lookupValue: ["qidiriladigan", "искомое_значение", "lookup_value"],
  tableArray: ["jadval", "таблица", "table_array"],
  colIndex: ["ustun_raqami", "номер_столбца", "col_index_num"],
  rowIndex: ["qator_raqami", "номер_строки", "row_index_num"],
  rangeLookup: ["taxminiy", "интервальный_просмотр", "range_lookup"],
  lookupArray: ["qidiruv_diapazoni", "просматриваемый_массив", "lookup_array"],
  returnArray: ["natija_diapazoni", "возвращаемый_массив", "return_array"],
  ifNotFound: ["topilmasa", "если_ничего_не_найдено", "if_not_found"],
  matchMode: ["moslik_turi", "режим_сопоставления", "match_mode"],
  matchType: ["moslik_turi", "тип_сопоставления", "match_type"],
  row: ["qator", "номер_строки", "row_num"],
  column: ["ustun", "номер_столбца", "column_num"],
  indexNum: ["tanlov_raqami", "номер_индекса", "index_num"],
  include: ["şart", "включить", "include"],
  ifEmpty: ["böş_bölsa", "если_пусто", "if_empty"],
  sortIndex: ["saralaş_ustuni", "индекс_сортировки", "sort_index"],
  sortOrder: ["tartib", "порядок_сортировки", "sort_order"],
  refText: ["havola_matni", "ссылка_на_ячейку", "ref_text"],
  rows: ["qatorlar", "смещ_по_строкам", "rows"],
  cols: ["ustunlar", "смещ_по_столбцам", "cols"],
  height: ["balandlik", "высота", "height"],
  width: ["kenglik", "ширина", "width"],
  link: ["manzil", "адрес", "link_location"],
  friendly: ["körinadigan_matn", "имя", "friendly_name"],
  text: ["matn", "текст", "text"],
  delimiter: ["ajratkiç", "разделитель", "delimiter"],
  ignoreEmpty: ["böşlarni_tashlab", "пропускать_пустые", "ignore_empty"],
  numChars: ["belgilar_soni", "число_знаков", "num_chars"],
  start: ["boşlanişi", "начальная_позиция", "start_num"],
  oldText: ["eski_matn", "стар_текст", "old_text"],
  newText: ["yangi_matn", "нов_текст", "new_text"],
  instance: ["nechançisi", "номер_вхождения", "instance_num"],
  findText: ["izlanadigan", "искомый_текст", "find_text"],
  withinText: ["matn_içida", "просматриваемый_текст", "within_text"],
  format: ["format", "формат", "format_text"],
  colDelimiter: ["ustun_ajratkiçi", "разделитель_столбцов", "col_delimiter"],
  rowDelimiter: ["qator_ajratkiçi", "разделитель_строк", "row_delimiter"],
  year: ["yil", "год", "year"],
  month: ["oy", "месяц", "month"],
  day: ["kun", "день", "day"],
  date: ["sana", "дата", "date"],
  startDate: ["boşlanğiç_sana", "нач_дата", "start_date"],
  endDate: ["tugaş_sana", "кон_дата", "end_date"],
  months: ["oylar", "число_месяцев", "months"],
  unit: ["birlik", "единица", "unit"],
  days: ["kunlar", "число_дней", "days"],
  holidays: ["bayramlar", "праздники", "holidays"],
  returnType: ["hisob_turi", "тип", "return_type"],
  rate: ["foiz_stavka", "ставка", "rate"],
  nper: ["davrlar_soni", "кпер", "nper"],
  pv: ["hozirgi_qiymat", "пс", "pv"],
  fv: ["kelajak_qiymat", "бс", "fv"],
  pmt: ["tölov", "плт", "pmt"],
  per: ["davr", "период", "per"],
  type: ["tölov_vaqti", "тип", "type"],
  values: ["qiymatlar", "значения", "values"],
  guess: ["taxmin", "предположение", "guess"],
} as const satisfies Record<string, L3>;

const a = (id: FnArg["id"], kind: ArgKind, extra: Partial<FnArg> = {}): FnArg => ({ id, kind, ...extra });
const opt = (id: FnArg["id"], kind: ArgKind): FnArg => a(id, kind, { optional: true });
const rep = (id: FnArg["id"], kind: ArgKind): FnArg => a(id, kind, { repeat: true });

export const FUNCTIONS: readonly FnDef[] = [
  // ── Math ───────────────────────────────────────────────────────────────
  { name: "SUM", cat: "math", args: [rep("number", "range")], example: "=SUM(B2:B20)",
    desc: ["Sonlarni qöşadi: kataklar, diapazonlar yoki qiymatlar yiğindisi.", "Складывает числа: ячейки, диапазоны или значения.", "Adds numbers: cells, ranges or values."] },
  { name: "SUMIF", cat: "math", args: [a("range", "range"), a("criteria", "criteria"), opt("sumRange", "range")], example: "=SUMIF(A2:A100,\"Toşkent\",C2:C100)",
    desc: ["Bitta şartga mos qatorlarning yiğindisi.", "Сумма по строкам, отвечающим одному условию.", "Adds the cells that meet one condition."] },
  { name: "SUMIFS", cat: "math", args: [a("sumRange", "range"), a("criteriaRange", "range"), a("criteria", "criteria"), opt("criteriaRange", "range"), opt("criteria", "criteria")], example: "=SUMIFS(D2:D100,A2:A100,\"Toşkent\",B2:B100,\">=2026-01-01\")",
    desc: ["Bir neçta şartga mos qatorlarning yiğindisi.", "Сумма по нескольким условиям.", "Adds the cells that meet several conditions."] },
  { name: "SUMPRODUCT", cat: "math", args: [rep("array", "range")], example: "=SUMPRODUCT(B2:B20,C2:C20)",
    desc: ["Massivlarni qatorma-qator köpaytirib, natijalarni qöşadi (masalan, miqdor × narx).", "Перемножает массивы построчно и складывает (например, количество × цена).", "Multiplies arrays row by row and adds the results (e.g. quantity × price)."] },
  { name: "SUBTOTAL", cat: "math", args: [a("fnNum", "number"), rep("ref", "range")], example: "=SUBTOTAL(109,D2:D100)",
    desc: ["Filtrda körinib turgan qatorlar böyiça jami (109 = yiğindi, 101 = örtaça, 103 = soni).", "Итог только по видимым строкам (109 = сумма, 101 = среднее, 103 = счёт).", "A total of the visible rows only (109 = sum, 101 = average, 103 = count)."] },
  { name: "PRODUCT", cat: "math", args: [rep("number", "range")], example: "=PRODUCT(B2,C2)",
    desc: ["Sonlarni bir-biriga köpaytiradi.", "Перемножает числа.", "Multiplies numbers."] },
  { name: "ROUND", cat: "math", args: [a("number", "value"), a("digits", "number")], example: "=ROUND(B2*1.12,0)",
    desc: ["Sonni berilgan xonagaça yaxlitlaydi (0 — butun, -3 — mingtagaça).", "Округляет до заданного числа разрядов (0 — до целого, -3 — до тысяч).", "Rounds to a number of digits (0 — whole number, -3 — thousands)."] },
  { name: "ROUNDUP", cat: "math", args: [a("number", "value"), a("digits", "number")], example: "=ROUNDUP(B2,0)",
    desc: ["Sonni yuqoriga yaxlitlaydi.", "Округляет вверх.", "Rounds up, away from zero."] },
  { name: "ROUNDDOWN", cat: "math", args: [a("number", "value"), a("digits", "number")], example: "=ROUNDDOWN(B2,0)",
    desc: ["Sonni pastga yaxlitlaydi.", "Округляет вниз.", "Rounds down, toward zero."] },
  { name: "INT", cat: "math", args: [a("number", "value")], example: "=INT(B2)",
    desc: ["Sonning butun qismi (pastga yaxlitlab).", "Целая часть числа (округление вниз).", "Rounds down to the nearest whole number."] },
  { name: "MOD", cat: "math", args: [a("number", "value"), a("divisor", "number")], example: "=MOD(A2,2)",
    desc: ["Bölişdan qolgan qoldiq.", "Остаток от деления.", "The remainder after division."] },
  { name: "ABS", cat: "math", args: [a("number", "value")], example: "=ABS(C2-B2)",
    desc: ["Sonning moduli (minus işorasiz).", "Модуль числа (без знака).", "The absolute value (without its sign)."] },
  { name: "POWER", cat: "math", args: [a("number", "value"), a("power", "number")], example: "=POWER(1+B1,5)",
    desc: ["Sonni darajaga kötaradi.", "Возводит число в степень.", "Raises a number to a power."] },
  { name: "SQRT", cat: "math", args: [a("number", "value")], example: "=SQRT(B2)",
    desc: ["Kvadrat ildiz.", "Квадратный корень.", "Square root."] },
  { name: "CEILING.MATH", cat: "math", args: [a("number", "value"), opt("significance", "number")], example: "=CEILING.MATH(B2,1000)",
    desc: ["Sonni berilgan karraligaça yuqoriga yaxlitlaydi (masalan, 1000 sömgaça).", "Округляет вверх до кратного (например, до 1000).", "Rounds up to a multiple (e.g. to the next 1,000)."] },
  { name: "RANDBETWEEN", cat: "math", args: [a("bottom", "number"), a("top", "number")], example: "=RANDBETWEEN(1,100)",
    desc: ["Ikki son orasidagi tasodifiy butun son.", "Случайное целое между двумя числами.", "A random whole number between two numbers."] },

  // ── Statistics ─────────────────────────────────────────────────────────
  { name: "AVERAGE", cat: "stat", args: [rep("number", "range")], example: "=AVERAGE(C2:C50)",
    desc: ["Örtaça arifmetik qiymat.", "Среднее арифметическое.", "The average (arithmetic mean)."] },
  { name: "AVERAGEIF", cat: "stat", args: [a("range", "range"), a("criteria", "criteria"), opt("avgRange", "range")], example: "=AVERAGEIF(B2:B50,\"Sotuvçi\",C2:C50)",
    desc: ["Şartga mos qatorlarning örtaçasi.", "Среднее по условию.", "The average of the cells that meet a condition."] },
  { name: "AVERAGEIFS", cat: "stat", args: [a("avgRange", "range"), a("criteriaRange", "range"), a("criteria", "criteria"), opt("criteriaRange", "range"), opt("criteria", "criteria")], example: "=AVERAGEIFS(D2:D50,A2:A50,\"Toşkent\",B2:B50,\"Sotuvçi\")",
    desc: ["Bir neçta şart böyiça örtaça.", "Среднее по нескольким условиям.", "The average for several conditions."] },
  { name: "COUNT", cat: "stat", args: [rep("value", "range")], example: "=COUNT(C2:C100)",
    desc: ["Sonli kataklar soni.", "Количество ячеек с числами.", "Counts the cells that hold numbers."] },
  { name: "COUNTA", cat: "stat", args: [rep("value", "range")], example: "=COUNTA(A2:A100)",
    desc: ["Böş bölmagan kataklar soni.", "Количество непустых ячеек.", "Counts the cells that are not empty."] },
  { name: "COUNTBLANK", cat: "stat", args: [a("range", "range")], example: "=COUNTBLANK(D2:D100)",
    desc: ["Böş kataklar soni.", "Количество пустых ячеек.", "Counts the empty cells."] },
  { name: "COUNTIF", cat: "stat", args: [a("range", "range"), a("criteria", "criteria")], example: "=COUNTIF(B2:B100,\"Bajarildi\")",
    desc: ["Şartga mos kataklar soni.", "Количество ячеек по условию.", "Counts the cells that meet a condition."] },
  { name: "COUNTIFS", cat: "stat", args: [a("criteriaRange", "range"), a("criteria", "criteria"), opt("criteriaRange", "range"), opt("criteria", "criteria")], example: "=COUNTIFS(A2:A100,\"Toşkent\",D2:D100,\">1000000\")",
    desc: ["Bir neçta şart böyiça sanaydi.", "Считает по нескольким условиям.", "Counts the rows that meet several conditions."] },
  { name: "MAX", cat: "stat", args: [rep("number", "range")], example: "=MAX(C2:C100)",
    desc: ["Eng katta qiymat.", "Наибольшее значение.", "The largest value."] },
  { name: "MIN", cat: "stat", args: [rep("number", "range")], example: "=MIN(C2:C100)",
    desc: ["Eng kiçik qiymat.", "Наименьшее значение.", "The smallest value."] },
  { name: "MAXIFS", cat: "stat", since: "2019", args: [a("maxRange", "range"), a("criteriaRange", "range"), a("criteria", "criteria")], example: "=MAXIFS(D2:D100,A2:A100,\"Toşkent\")",
    desc: ["Şartga mos qatorlar içida eng kattasi.", "Максимум по условию.", "The largest value that meets a condition."] },
  { name: "MINIFS", cat: "stat", since: "2019", args: [a("minRange", "range"), a("criteriaRange", "range"), a("criteria", "criteria")], example: "=MINIFS(D2:D100,A2:A100,\"Toşkent\")",
    desc: ["Şartga mos qatorlar içida eng kiçigi.", "Минимум по условию.", "The smallest value that meets a condition."] },
  { name: "MEDIAN", cat: "stat", args: [rep("number", "range")], example: "=MEDIAN(C2:C100)",
    desc: ["Mediana: tartiblanganda örtadagi qiymat.", "Медиана: значение в середине упорядоченного ряда.", "The median: the middle value."] },
  { name: "MODE.SNGL", cat: "stat", args: [rep("number", "range")], example: "=MODE.SNGL(C2:C100)",
    desc: ["Eng köp takrorlanadigan son.", "Наиболее частое значение.", "The most frequent value."] },
  { name: "LARGE", cat: "stat", args: [a("array", "range"), a("k", "number")], example: "=LARGE(D2:D100,3)",
    desc: ["k-çi eng katta qiymat (masalan, 3-örin).", "k-е по величине значение (например, 3-е место).", "The k-th largest value (e.g. 3rd place)."] },
  { name: "SMALL", cat: "stat", args: [a("array", "range"), a("k", "number")], example: "=SMALL(D2:D100,1)",
    desc: ["k-çi eng kiçik qiymat.", "k-е наименьшее значение.", "The k-th smallest value."] },
  { name: "RANK.EQ", cat: "stat", args: [a("number", "value"), a("ref", "range"), opt("order", "number")], example: "=RANK.EQ(D2,$D$2:$D$100)",
    desc: ["Sonning röyxatdagi örni (reyting).", "Ранг числа в списке.", "The rank of a number in a list."] },
  { name: "STDEV.S", cat: "stat", args: [rep("number", "range")], example: "=STDEV.S(C2:C100)",
    desc: ["Standart çetlaniş (tanlanma böyiça).", "Стандартное отклонение (по выборке).", "Standard deviation of a sample."] },

  // ── Logical ────────────────────────────────────────────────────────────
  { name: "IF", cat: "logic", args: [a("test", "value"), a("ifTrue", "text"), opt("ifFalse", "text")], example: "=IF(D2>=5000000,\"Yuqori\",\"Örtaça\")",
    desc: ["Şart rost bölsa bir qiymat, aks holda boşqasini qaytaradi.", "Возвращает одно значение, если условие истинно, и другое — если ложно.", "Returns one value if a condition is true and another if it is false."] },
  { name: "IFS", cat: "logic", since: "2019", args: [a("test", "value"), a("ifTrue", "text"), opt("test", "value"), opt("ifTrue", "text"), opt("test", "value"), opt("ifTrue", "text")], example: "=IFS(B2>=90,\"A\",B2>=70,\"B\",TRUE,\"C\")",
    desc: ["Bir neçta şartni ketma-ket tekşiradi: birinçi rost şartning natijasi.", "Проверяет условия по порядку и возвращает результат первого истинного.", "Checks conditions in order and returns the result of the first true one."] },
  { name: "AND", cat: "logic", args: [rep("logical", "value")], example: "=AND(B2>0,C2<>\"\")",
    desc: ["Hamma şartlar rost bölsa — TRUE.", "TRUE, если все условия истинны.", "TRUE if all conditions are true."] },
  { name: "OR", cat: "logic", args: [rep("logical", "value")], example: "=OR(B2=\"Toşkent\",B2=\"Samarqand\")",
    desc: ["Kamida bitta şart rost bölsa — TRUE.", "TRUE, если хотя бы одно условие истинно.", "TRUE if any condition is true."] },
  { name: "NOT", cat: "logic", args: [a("logical", "value")], example: "=NOT(ISBLANK(A2))",
    desc: ["Mantiqiy qiymatni teskarisiga aylantiradi.", "Меняет логическое значение на противоположное.", "Reverses a logical value."] },
  { name: "IFERROR", cat: "logic", args: [a("value", "value"), a("valueIfError", "text")], example: "=IFERROR(C2/B2,0)",
    desc: ["Formula xato bersa (#N/A, #DIV/0!…), örniga boşqa qiymat çiqaradi.", "Если формула даёт ошибку, возвращает другое значение.", "Returns another value when a formula gives an error."] },
  { name: "IFNA", cat: "logic", args: [a("value", "value"), a("valueIfNa", "text")], example: "=IFNA(VLOOKUP(A2,F:G,2,FALSE),\"Topilmadi\")",
    desc: ["Faqat #N/A (topilmadi) xatosini almaştiradi.", "Заменяет только ошибку #Н/Д.", "Replaces only the #N/A error."] },
  { name: "SWITCH", cat: "logic", since: "2019", args: [a("expression", "value"), a("match", "text"), a("result", "text"), opt("match", "text"), opt("result", "text"), opt("ifFalse", "text")], example: "=SWITCH(B2,1,\"Yanvar\",2,\"Fevral\",\"Boşqa\")",
    desc: ["Qiymatni röyxat bilan soliştirib, mosiga tegişli natijani qaytaradi.", "Сравнивает значение со списком и возвращает соответствующий результат.", "Compares a value with a list and returns the matching result."] },

  // ── Lookup ─────────────────────────────────────────────────────────────
  { name: "VLOOKUP", cat: "lookup", args: [a("lookupValue", "value"), a("tableArray", "range"), a("colIndex", "number"), opt("rangeLookup", "bool")], example: "=VLOOKUP(A2,Narxlar!A:C,3,FALSE)",
    desc: ["Jadvalning birinçi ustunidan qiymatni topib, şu qatordagi boşqa ustundan natija oladi. Aniq qidiruv uçun oxirgisi FALSE.", "Ищет значение в первом столбце таблицы и возвращает значение из другого столбца. Для точного поиска — FALSE.", "Finds a value in the first column of a table and returns a value from another column. Use FALSE for an exact match."] },
  { name: "HLOOKUP", cat: "lookup", args: [a("lookupValue", "value"), a("tableArray", "range"), a("rowIndex", "number"), opt("rangeLookup", "bool")], example: "=HLOOKUP(\"Mart\",A1:M5,3,FALSE)",
    desc: ["VLOOKUP kabi, lekin birinçi qatordan qidiradi.", "Как ВПР, но ищет в первой строке.", "Like VLOOKUP, but searches the first row."] },
  { name: "XLOOKUP", cat: "lookup", since: "365", args: [a("lookupValue", "value"), a("lookupArray", "range"), a("returnArray", "range"), opt("ifNotFound", "text"), opt("matchMode", "number")], example: "=XLOOKUP(A2,Narxlar!A:A,Narxlar!C:C,\"Yöq\")",
    desc: ["Zamonaviy qidiruv: istalgan ustundan topib, istalgan ustundan qaytaradi.", "Современный поиск: ищет в любом столбце и возвращает из любого.", "Modern lookup: search any column, return from any column."] },
  { name: "INDEX", cat: "lookup", args: [a("array", "range"), a("row", "number"), opt("column", "number")], example: "=INDEX(C2:C100,MATCH(F2,A2:A100,0))",
    desc: ["Diapazondagi berilgan qator va ustundagi qiymat. MATCH bilan birga — kuçli qidiruv.", "Значение по номеру строки и столбца. Вместе с ПОИСКПОЗ — мощный поиск.", "The value at a row and column of a range. With MATCH it makes a powerful lookup."] },
  { name: "MATCH", cat: "lookup", args: [a("lookupValue", "value"), a("lookupArray", "range"), opt("matchType", "number")], example: "=MATCH(F2,A2:A100,0)",
    desc: ["Qiymat röyxatda neçançi örinda turganini topadi (0 — aniq).", "Позиция значения в списке (0 — точное совпадение).", "The position of a value in a list (0 — exact match)."] },
  { name: "XMATCH", cat: "lookup", since: "365", args: [a("lookupValue", "value"), a("lookupArray", "range"), opt("matchMode", "number")], example: "=XMATCH(F2,A2:A100)",
    desc: ["MATCH ning zamonaviy varianti (standart böyiça aniq qidiradi).", "Современный ПОИСКПОЗ (по умолчанию точный).", "The modern MATCH (exact by default)."] },
  { name: "CHOOSE", cat: "lookup", args: [a("indexNum", "number"), rep("value", "text")], example: "=CHOOSE(WEEKDAY(A2,2),\"Du\",\"Se\",\"Ça\",\"Pa\",\"Ju\",\"Şa\",\"Ya\")",
    desc: ["Raqam böyiça röyxatdagi qiymatni tanlaydi.", "Выбирает значение из списка по номеру.", "Picks a value from a list by its number."] },
  { name: "FILTER", cat: "lookup", since: "365", args: [a("array", "range"), a("include", "value"), opt("ifEmpty", "text")], example: "=FILTER(A2:D100,C2:C100=\"Toşkent\",\"Yöq\")",
    desc: ["Şartga mos qatorlarni alohida çiqarib beradi (dinamik).", "Выводит строки, отвечающие условию (динамически).", "Returns the rows that meet a condition (dynamic array)."] },
  { name: "UNIQUE", cat: "lookup", since: "365", args: [a("array", "range")], example: "=UNIQUE(B2:B100)",
    desc: ["Takrorlanmaydigan qiymatlar röyxati.", "Список уникальных значений.", "A list of the unique values."] },
  { name: "SORT", cat: "lookup", since: "365", args: [a("array", "range"), opt("sortIndex", "number"), opt("sortOrder", "number")], example: "=SORT(A2:D100,4,-1)",
    desc: ["Diapazonni saralangan holda çiqaradi (-1 — kamayiş).", "Выводит отсортированный диапазон (-1 — по убыванию).", "Returns a sorted copy of a range (-1 — descending)."] },
  { name: "INDIRECT", cat: "lookup", args: [a("refText", "text")], example: "=INDIRECT(\"'\"&A1&\"'!B2\")",
    desc: ["Matn körinişidagi manzilni havolaga aylantiradi.", "Превращает текст с адресом в ссылку.", "Turns an address written as text into a reference."] },
  { name: "OFFSET", cat: "lookup", args: [a("ref", "range"), a("rows", "number"), a("cols", "number"), opt("height", "number"), opt("width", "number")], example: "=SUM(OFFSET(B1,1,0,12,1))",
    desc: ["Boşlanğiç katakdan siljigan diapazon.", "Диапазон, смещённый от начальной ячейки.", "A range shifted from a starting cell."] },
  { name: "ROW", cat: "lookup", args: [opt("ref", "range")], example: "=ROW()-1",
    desc: ["Qator raqami (tartib raqam qöyiş uçun qulay).", "Номер строки (удобно для нумерации).", "The row number (handy for numbering)."] },
  { name: "COLUMN", cat: "lookup", args: [opt("ref", "range")], example: "=COLUMN()",
    desc: ["Ustun raqami.", "Номер столбца.", "The column number."] },
  { name: "HYPERLINK", cat: "lookup", args: [a("link", "text"), opt("friendly", "text")], example: "=HYPERLINK(\"https://qalamly.uz\",\"Sayt\")",
    desc: ["Bosiladigan havola yaratadi.", "Создаёт кликабельную ссылку.", "Makes a clickable link."] },

  // ── Text ───────────────────────────────────────────────────────────────
  { name: "CONCAT", cat: "text", since: "2019", args: [rep("text", "text")], example: "=CONCAT(A2,\" \",B2)",
    desc: ["Matnlarni birlaştiradi.", "Объединяет тексты.", "Joins texts together."] },
  { name: "TEXTJOIN", cat: "text", since: "2019", args: [a("delimiter", "text"), a("ignoreEmpty", "bool"), rep("text", "range")], example: "=TEXTJOIN(\", \",TRUE,A2:A10)",
    desc: ["Diapazondagi matnlarni ajratkiç bilan birlaştiradi.", "Объединяет тексты диапазона через разделитель.", "Joins the texts of a range with a delimiter."] },
  { name: "LEFT", cat: "text", args: [a("text", "text"), opt("numChars", "number")], example: "=LEFT(A2,3)",
    desc: ["Matnning boşidan berilgan sondagi belgilar.", "Первые символы текста.", "The first characters of a text."] },
  { name: "RIGHT", cat: "text", args: [a("text", "text"), opt("numChars", "number")], example: "=RIGHT(A2,4)",
    desc: ["Matnning oxiridan berilgan sondagi belgilar.", "Последние символы текста.", "The last characters of a text."] },
  { name: "MID", cat: "text", args: [a("text", "text"), a("start", "number"), a("numChars", "number")], example: "=MID(A2,5,3)",
    desc: ["Matnning örtasidan, berilgan örindan boşlab belgilar.", "Символы из середины текста.", "Characters from the middle of a text."] },
  { name: "LEN", cat: "text", args: [a("text", "text")], example: "=LEN(A2)",
    desc: ["Matndagi belgilar soni.", "Количество символов.", "The number of characters."] },
  { name: "TRIM", cat: "text", args: [a("text", "text")], example: "=TRIM(A2)",
    desc: ["Ortiqça böşliqlarni olib taşlaydi.", "Удаляет лишние пробелы.", "Removes extra spaces."] },
  { name: "UPPER", cat: "text", args: [a("text", "text")], example: "=UPPER(A2)",
    desc: ["Hamma harflarni katta qiladi.", "Все буквы прописные.", "Makes all letters upper case."] },
  { name: "LOWER", cat: "text", args: [a("text", "text")], example: "=LOWER(A2)",
    desc: ["Hamma harflarni kiçik qiladi.", "Все буквы строчные.", "Makes all letters lower case."] },
  { name: "PROPER", cat: "text", args: [a("text", "text")], example: "=PROPER(A2)",
    desc: ["Har bir söz boşini katta harf qiladi.", "Каждое слово с прописной буквы.", "Capitalises each word."] },
  { name: "SUBSTITUTE", cat: "text", args: [a("text", "text"), a("oldText", "text"), a("newText", "text"), opt("instance", "number")], example: "=SUBSTITUTE(A2,\"-\",\"\")",
    desc: ["Matn içidagi bir böğinni boşqasiga almaştiradi.", "Заменяет часть текста другой.", "Replaces part of a text with another."] },
  { name: "FIND", cat: "text", args: [a("findText", "text"), a("withinText", "text"), opt("start", "number")], example: "=FIND(\"@\",A2)",
    desc: ["Matn içida böğin qayerda turganini topadi (katta-kiçik harfni farqlaydi).", "Позиция подстроки (с учётом регистра).", "Where a piece of text starts (case-sensitive)."] },
  { name: "SEARCH", cat: "text", args: [a("findText", "text"), a("withinText", "text"), opt("start", "number")], example: "=ISNUMBER(SEARCH(\"mçj\",A2))",
    desc: ["FIND kabi, lekin katta-kiçik harfni farqlamaydi.", "Как НАЙТИ, но без учёта регистра.", "Like FIND, but not case-sensitive."] },
  { name: "TEXT", cat: "text", args: [a("value", "value"), a("format", "text")], example: "=TEXT(A2,\"dd.mm.yyyy\")",
    desc: ["Son yoki sanani kerakli körinişdagi matnga aylantiradi.", "Превращает число или дату в текст нужного формата.", "Turns a number or date into text in a format."] },
  { name: "VALUE", cat: "text", args: [a("text", "text")], example: "=VALUE(A2)",
    desc: ["Matn körinişidagi sonni haqiqiy songa aylantiradi.", "Превращает текст с числом в число.", "Turns a number stored as text into a number."] },
  { name: "TEXTBEFORE", cat: "text", since: "365", args: [a("text", "text"), a("delimiter", "text"), opt("instance", "number")], example: "=TEXTBEFORE(A2,\" \")",
    desc: ["Ajratkiçgaça bölgan qism (masalan, familiya).", "Текст до разделителя.", "The text before a delimiter."] },
  { name: "TEXTAFTER", cat: "text", since: "365", args: [a("text", "text"), a("delimiter", "text"), opt("instance", "number")], example: "=TEXTAFTER(A2,\" \")",
    desc: ["Ajratkiçdan keyingi qism.", "Текст после разделителя.", "The text after a delimiter."] },
  { name: "TEXTSPLIT", cat: "text", since: "365", args: [a("text", "text"), a("colDelimiter", "text"), opt("rowDelimiter", "text")], example: "=TEXTSPLIT(A2,\" \")",
    desc: ["Matnni ajratkiç böyiça ustunlarga böladi.", "Делит текст по разделителю на столбцы.", "Splits text into columns at a delimiter."] },

  // ── Date & time ────────────────────────────────────────────────────────
  { name: "TODAY", cat: "date", args: [], example: "=TODAY()",
    desc: ["Bugungi sana (har kuni yangilanadi).", "Сегодняшняя дата.", "Today's date."] },
  { name: "NOW", cat: "date", args: [], example: "=NOW()",
    desc: ["Hozirgi sana va vaqt.", "Текущие дата и время.", "The current date and time."] },
  { name: "DATE", cat: "date", args: [a("year", "number"), a("month", "number"), a("day", "number")], example: "=DATE(2026,12,31)",
    desc: ["Yil, oy va kundan sana yasaydi.", "Дата из года, месяца и дня.", "Makes a date from year, month and day."] },
  { name: "YEAR", cat: "date", args: [a("date", "value")], example: "=YEAR(A2)",
    desc: ["Sanadan yilni oladi.", "Год из даты.", "The year of a date."] },
  { name: "MONTH", cat: "date", args: [a("date", "value")], example: "=MONTH(A2)",
    desc: ["Sanadan oyni oladi (1–12).", "Месяц из даты (1–12).", "The month of a date (1–12)."] },
  { name: "DAY", cat: "date", args: [a("date", "value")], example: "=DAY(A2)",
    desc: ["Sanadan kunni oladi.", "День из даты.", "The day of a date."] },
  { name: "WEEKDAY", cat: "date", args: [a("date", "value"), opt("returnType", "number")], example: "=WEEKDAY(A2,2)",
    desc: ["Hafta kuni raqami (2 — duşanba = 1).", "День недели (2 — понедельник = 1).", "The day of the week (2 — Monday = 1)."] },
  { name: "EDATE", cat: "date", args: [a("startDate", "value"), a("months", "number")], example: "=EDATE(A2,12)",
    desc: ["Sanaga oylar qöşadi (muddat, şartnoma tugaşi).", "Дата через N месяцев.", "A date some months later (deadlines, contract ends)."] },
  { name: "EOMONTH", cat: "date", args: [a("startDate", "value"), a("months", "number")], example: "=EOMONTH(A2,0)",
    desc: ["Oyning oxirgi kuni.", "Последний день месяца.", "The last day of a month."] },
  { name: "DATEDIF", cat: "date", args: [a("startDate", "value"), a("endDate", "value"), a("unit", "text")], example: "=DATEDIF(B2,TODAY(),\"Y\")",
    desc: ["Ikki sana orasidagi farq: \"Y\" — yil (yoş, staj), \"M\" — oy, \"D\" — kun.", "Разница дат: \"Y\" — годы (возраст, стаж), \"M\" — месяцы, \"D\" — дни.", "The gap between dates: \"Y\" years (age, service), \"M\" months, \"D\" days."] },
  { name: "DAYS", cat: "date", args: [a("endDate", "value"), a("startDate", "value")], example: "=DAYS(C2,B2)",
    desc: ["Ikki sana orasidagi kunlar soni.", "Число дней между датами.", "The number of days between two dates."] },
  { name: "NETWORKDAYS", cat: "date", args: [a("startDate", "value"), a("endDate", "value"), opt("holidays", "range")], example: "=NETWORKDAYS(B2,C2,Bayramlar!A:A)",
    desc: ["Ikki sana orasidagi iş kunlari (şanba-yakşanbasiz, bayramlarni ayirib).", "Рабочие дни между датами (без выходных и праздников).", "Working days between dates (no weekends or holidays)."] },
  { name: "WORKDAY", cat: "date", args: [a("startDate", "value"), a("days", "number"), opt("holidays", "range")], example: "=WORKDAY(B2,10)",
    desc: ["Berilgan iş kunidan keyingi sana.", "Дата через N рабочих дней.", "The date some working days later."] },
  { name: "WEEKNUM", cat: "date", args: [a("date", "value"), opt("returnType", "number")], example: "=WEEKNUM(A2,2)",
    desc: ["Yil içidagi hafta raqami.", "Номер недели в году.", "The week number in the year."] },

  // ── Finance ────────────────────────────────────────────────────────────
  { name: "PMT", cat: "finance", args: [a("rate", "value"), a("nper", "number"), a("pv", "value"), opt("fv", "value"), opt("type", "number")], example: "=PMT(24%/12,36,-50000000)",
    desc: ["Kredit uçun oylik tölov (annuitet). Yillik foizni 12 ga böling.", "Ежемесячный платёж по кредиту (аннуитет). Годовую ставку делите на 12.", "The monthly loan payment (annuity). Divide the yearly rate by 12."] },
  { name: "IPMT", cat: "finance", args: [a("rate", "value"), a("per", "number"), a("nper", "number"), a("pv", "value")], example: "=IPMT(24%/12,1,36,-50000000)",
    desc: ["Tölovning foiz qismi (berilgan oy uçun).", "Процентная часть платежа за период.", "The interest part of a payment for a period."] },
  { name: "PPMT", cat: "finance", args: [a("rate", "value"), a("per", "number"), a("nper", "number"), a("pv", "value")], example: "=PPMT(24%/12,1,36,-50000000)",
    desc: ["Tölovning asosiy qarz qismi.", "Часть платежа в погашение долга.", "The principal part of a payment."] },
  { name: "FV", cat: "finance", args: [a("rate", "value"), a("nper", "number"), a("pmt", "value"), opt("pv", "value")], example: "=FV(18%/12,24,-1000000)",
    desc: ["Omonatning kelajakdagi qiymati.", "Будущая стоимость вклада.", "The future value of savings."] },
  { name: "PV", cat: "finance", args: [a("rate", "value"), a("nper", "number"), a("pmt", "value"), opt("fv", "value")], example: "=PV(20%/12,24,-2000000)",
    desc: ["Kelajakdagi tölovlarning hozirgi qiymati.", "Приведённая стоимость будущих платежей.", "The present value of future payments."] },
  { name: "NPV", cat: "finance", args: [a("rate", "value"), rep("values", "range")], example: "=NPV(15%,C2:C6)+B2",
    desc: ["Loyihaning sof diskontlangan daromadi.", "Чистая приведённая стоимость.", "Net present value of cash flows."] },
  { name: "IRR", cat: "finance", args: [a("values", "range"), opt("guess", "value")], example: "=IRR(B2:B7)",
    desc: ["Investitsiyaning içki daromadlilik darajasi.", "Внутренняя ставка доходности.", "Internal rate of return."] },
  { name: "RATE", cat: "finance", args: [a("nper", "number"), a("pmt", "value"), a("pv", "value")], example: "=RATE(36,-2000000,50000000)*12",
    desc: ["Kreditning foiz stavkasi (davr uçun).", "Ставка по кредиту за период.", "The interest rate per period."] },
  { name: "NPER", cat: "finance", args: [a("rate", "value"), a("pmt", "value"), a("pv", "value")], example: "=NPER(24%/12,-3000000,50000000)",
    desc: ["Kreditni yopiş uçun neçta tölov kerak.", "Сколько платежей нужно для погашения.", "How many payments pay off a loan."] },

  // ── Information ────────────────────────────────────────────────────────
  { name: "ISBLANK", cat: "info", args: [a("value", "range")], example: "=ISBLANK(A2)",
    desc: ["Katak böşligini tekşiradi.", "Проверяет, пуста ли ячейка.", "Checks whether a cell is empty."] },
  { name: "ISNUMBER", cat: "info", args: [a("value", "value")], example: "=ISNUMBER(A2)",
    desc: ["Qiymat son ekanini tekşiradi.", "Проверяет, число ли это.", "Checks whether a value is a number."] },
  { name: "ISTEXT", cat: "info", args: [a("value", "value")], example: "=ISTEXT(A2)",
    desc: ["Qiymat matn ekanini tekşiradi.", "Проверяет, текст ли это.", "Checks whether a value is text."] },
  { name: "ISERROR", cat: "info", args: [a("value", "value")], example: "=ISERROR(C2/B2)",
    desc: ["Qiymat xato ekanini tekşiradi.", "Проверяет, ошибка ли это.", "Checks whether a value is an error."] },
];

/** The ones most people need, in the order shown on "Popular". */
export const POPULAR = ["SUM", "SUMIFS", "AVERAGE", "COUNTIF", "IF", "IFERROR", "VLOOKUP", "XLOOKUP", "INDEX", "MATCH",
  "ROUND", "TEXT", "CONCAT", "DATEDIF", "TODAY", "PMT", "MAX", "MIN", "SUBTOTAL", "TRIM"];

export const byName = (name: string) => FUNCTIONS.find((f) => f.name === name);

export function inCategory(cat: Category): FnDef[] {
  if (cat === "popular") return POPULAR.map(byName).filter((f): f is FnDef => !!f);
  return FUNCTIONS.filter((f) => f.cat === cat);
}

/** Functions whose name, description or arguments match the query, in any language; names first. */
export function searchFunctions(query: string): FnDef[] {
  const q = query.trim().toLowerCase();
  if (!q) return [];
  const byNameHits = FUNCTIONS.filter((f) => f.name.toLowerCase().includes(q));
  const rest = FUNCTIONS.filter((f) => !byNameHits.includes(f) && f.desc.some((d) => d.toLowerCase().includes(q)));
  return [...byNameHits.sort((x, y) => Number(!x.name.toLowerCase().startsWith(q)) - Number(!y.name.toLowerCase().startsWith(q))), ...rest];
}

/** "SUMIF(diapazon, şart, [yiğindi_diapazoni])" in the interface language. */
export function syntax(f: FnDef, lang: string): string {
  const parts = f.args.map((x) => {
    const n = pick(ARG[x.id], lang) + (x.repeat ? "1" : "");
    return x.optional ? `[${n}]` : n;
  });
  if (f.args.some((x) => x.repeat)) parts.push("…");
  return `${f.name}(${parts.join(", ")})`;
}

// ── Building the formula ─────────────────────────────────────────────────

// Built at run time: Office 2016/2019 (IE11) shares this module and has no \p{…} (there: Latin and Cyrillic letters).
const CELLS = "(?:\\$?[A-Z]{1,3}\\$?\\d+(?::\\$?[A-Z]{1,3}\\$?\\d+)?|\\$?[A-Z]{1,3}:\\$?[A-Z]{1,3}|\\$?\\d+:\\$?\\d+)$";
const REF = propRegex(
  "^(?:(?:'[^']+'|[\\p{L}_][\\p{L}\\p{N}_.]*)!)?" + CELLS,
  "^(?:(?:'[^']+'|[A-Za-z_À-ɏЀ-ӿ][A-Za-z0-9_.À-ɏЀ-ӿ]*)!)?" + CELLS,
);
const NUMBER = /^-?\d+(?:[.,]\d+)?%?$/;

/** Is this a cell or range reference ("B2", "A:A", "'Savdo 2026'!B2:B9")? */
export const isReference = (s: string) => REF.test(s.trim());

/**
 * One argument as it goes into the formula. What the user typed is kept as it is, except that a
 * "text" or "criteria" argument written as plain words is quoted ("Toşkent" → "\"Toşkent\"",
 * >100 → "\">100\""), and a decimal comma becomes a dot.
 */
export function argText(raw: string, kind: ArgKind): string {
  const s = raw.trim();
  if (!s) return "";
  if (s.startsWith("=")) return s.slice(1).trim();
  if (NUMBER.test(s)) return s.replace(",", ".");
  if (kind === "bool") {
    const v = s.toLowerCase();
    if (["true", "rost", "ha", "истина", "да", "1"].includes(v)) return "TRUE";
    if (["false", "yolğon", "yolg'on", "yöq", "yo'q", "ложь", "нет", "0"].includes(v)) return "FALSE";
    return s;
  }
  if (kind !== "text" && kind !== "criteria") return s;
  // [\s\S] rather than the s flag: Office 2016/2019 (IE11) shares this module.
  if (/^"[\s\S]*"$/.test(s) || isReference(s) || /^[A-Z][A-Z0-9.]*\([\s\S]*\)$/.test(s) || /^(TRUE|FALSE)$/i.test(s)) return s;
  return `"${s.replace(/"/g, '""')}"`;
}

/** "=NAME(a,b,c)" from the argument fields; empty trailing optional arguments are left out. */
export function buildFormula(name: string, args: readonly { raw: string; kind: ArgKind }[]): string {
  const parts = args.map((x) => argText(x.raw, x.kind));
  while (parts.length && parts[parts.length - 1] === "") parts.pop();
  return `=${name}(${parts.join(",")})`;
}

/** The arguments still missing: required ones left empty. */
export function missingArgs(f: FnDef, values: readonly string[]): number[] {
  return f.args.flatMap((x, i) => (!x.optional && !(values[i] ?? "").trim() ? [i] : []));
}
