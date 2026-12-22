export type TemplateRow = {
  row: number;
  label: string;
  unit: string;
};

export const STEEL_ROWS: readonly TemplateRow[] = [
  { row: 13, label: "А-I (240) Ø 6 мм", unit: "кг" },
  { row: 14, label: "А-I (240) Ø 8 мм", unit: "кг" },
  { row: 15, label: "А-I (240) Ø 10 мм", unit: "кг" },
  { row: 16, label: "А-I (240) Ø 12 мм", unit: "кг" },
  { row: 17, label: "А-I (240) Ø 14 мм", unit: "кг" },
  { row: 18, label: "А-I (240) Ø 16 мм", unit: "кг" },
  { row: 19, label: "А-I (240) Ø 18 мм", unit: "кг" },
  { row: 20, label: "А-I (240) Ø 20 мм", unit: "кг" },
  { row: 21, label: "А-I (240) Ø 22 мм", unit: "кг" },
  { row: 22, label: "А-I (240) Ø 28 мм", unit: "кг" },
  { row: 24, label: "А500С Ø6 мм", unit: "кг" },
  { row: 25, label: "А500С Ø8 мм", unit: "кг" },
  { row: 26, label: "А500С Ø10 мм", unit: "кг" },
  { row: 27, label: "А500С Ø12 мм", unit: "кг" },
  { row: 28, label: "А500С Ø14 мм", unit: "кг" },
  { row: 29, label: "А500С Ø16 мм", unit: "кг" },
  { row: 30, label: "А500С Ø18 мм", unit: "кг" },
  { row: 31, label: "А500С Ø 20 мм", unit: "кг" },
  { row: 32, label: "А500С Ø 22 мм", unit: "кг" },
  { row: 33, label: "А500С Ø 25 мм", unit: "кг" },
  { row: 34, label: "А500С Ø 28 мм", unit: "кг" },
  { row: 35, label: "А500С Ø 32 мм", unit: "кг" },
  { row: 37, label: "АIII 25Г2С Ø10", unit: "кг" },
  { row: 38, label: "АIII 25Г2С Ø12", unit: "кг" },
  { row: 39, label: "АIII 25Г2С Ø14", unit: "кг" },
  { row: 40, label: "АIII 25Г2С Ø16", unit: "кг" },
  { row: 41, label: "АIII 25Г2С Ø18", unit: "кг" },
  { row: 42, label: "АIII 25Г2С Ø20", unit: "кг" },
  { row: 43, label: "АIII 25Г2С Ø22", unit: "кг" },
  { row: 44, label: "АIII 25Г2С Ø25", unit: "кг" },
  { row: 45, label: "АIII 25Г2С Ø28", unit: "кг" },
  { row: 46, label: "АIII 25Г2С Ø32", unit: "кг" },
  { row: 47, label: "АIII 25Г2С Ø36", unit: "кг" },
  { row: 49, label: "ВР-1 4,8 мм", unit: "кг" },
  { row: 50, label: "ВР-1 5 мм", unit: "кг" },
];

export const ROLLED_ROWS: readonly TemplateRow[] = [
  { row: 52, label: "Уголок 90*90*7 (12 м)", unit: "кг" },
  { row: 53, label: "Уголок 50*50*5 (12 м)", unit: "кг" },
  { row: 54, label: "Уголок 100*100*7 (12 м)", unit: "кг" },
  { row: 55, label: "Уголок 100*100*8 (12 м)", unit: "кг" },
  { row: 56, label: "Уголок 100*100*10 (12 м)", unit: "кг" },
  { row: 57, label: "Уголок 110*110*8 (12 м)", unit: "кг" },
  { row: 58, label: "Лист Ст3 6*1500*6000 г/к, строка 58", unit: "кг" },
  { row: 59, label: "Лист Ст3 6*1500*6000 г/к, строка 59", unit: "кг" },
  { row: 60, label: "Лист Ст3 8*1500*6000 г/к", unit: "кг" },
  { row: 61, label: "Лист Ст3 10*1500*6000 г/к", unit: "кг" },
  { row: 62, label: "Лист Ст3 12*1500*6000 г/к", unit: "кг" },
  { row: 63, label: "Лист Ст3 16*1500*6000 г/к", unit: "кг" },
  { row: 64, label: "Лист Ст3 20*1500*6000 г/к", unit: "кг" },
  { row: 65, label: "Труба ЭС 76*3 (12 м)", unit: "кг" },
  { row: 66, label: "Труба ЭС 57*3,5 (12 м)", unit: "кг" },
  { row: 67, label: "Швеллер 24П", unit: "кг" },
  { row: 68, label: "Уголок 125*125*8 (12 м)", unit: "кг" },
  { row: 69, label: "Двутавр 30К2", unit: "кг" },
  { row: 70, label: "Труба ПНД 32", unit: "кг" },
  { row: 71, label: "Пенополистирол ППС 35", unit: "м3" },
  { row: 72, label: "Минераловатные плиты", unit: "м3" },
  { row: 73, label: "Сетка сварная 100*100*10 (2450*3830)", unit: "шт" },
  { row: 74, label: "Сетка сварная 100*100*10 (2450*3710)", unit: "шт" },
  { row: 75, label: "Сетка сварная 100*100*10 (2450*5400)", unit: "шт" },
  { row: 76, label: "Сетка сварная 150*150 (2050*5900)", unit: "шт" },
  { row: 77, label: "Деревянный брус 100*50", unit: "м3" },
  { row: 78, label: "Уголок 75*75*5", unit: "кг" },
  { row: 79, label: "Лист Ст3 25*1500*6000 г/к", unit: "кг" },
  { row: 80, label: "Уголок 100*63*8 (12 м)", unit: "кг" },
  { row: 81, label: "Лист Ст3 14*1500*6000 г/к", unit: "кг" },
  { row: 82, label: "Уголок 160*100*10 (12 м)", unit: "кг" },
];

export const EMBED_ROWS: readonly number[] = [
  85, 86, 87, 88, 89, 90, 91, 92, 93, 94, 95, 96, 97, 98, 99, 100,
];

export const CONSUMABLE_ROWS: readonly TemplateRow[] = [
  { row: 103, label: "Фиксаторы", unit: "шт" },
  { row: 104, label: "Пиломатериал", unit: "м3" },
  { row: 105, label: "Смазка", unit: "кг" },
  { row: 108, label: "Вес арматуры для электродов каркаса", unit: "" },
  { row: 109, label: "Краска-грунт", unit: "кг" },
];

export const STEEL_SUM_ROWS: readonly number[] = STEEL_ROWS.map((item) => item.row);

export const ITEM_INPUT_ROWS: readonly TemplateRow[] = [
  ...STEEL_ROWS,
  ...ROLLED_ROWS,
  ...CONSUMABLE_ROWS,
];
