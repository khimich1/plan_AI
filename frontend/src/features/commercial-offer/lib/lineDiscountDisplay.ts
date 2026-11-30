import { toNumber } from "@/features/commercial-offer/lib/formatOfferNumbers";

const quantizeMoney = (value: number): number =>
  Math.round((value + Number.EPSILON) * 100) / 100;

export const discountPercentInRange = (value: number): boolean =>
  Number.isFinite(value) && value >= -100 && value <= 100;

/** Пустая колонка равна проценту шапки. Явный 0 и минус не заменяются. */
export const resolvedLineDiscount = (linePercent: unknown, headerPercent: unknown): number => {
  if (linePercent === null || linePercent === undefined || linePercent === "") {
    return toNumber(headerPercent) ?? 0;
  }
  const parsed = toNumber(linePercent);
  return parsed === null ? (toNumber(headerPercent) ?? 0) : parsed;
};

export const discountedUnitPrice = (
  unitPrice: unknown,
  discountPercent: unknown,
): number | null => {
  const price = toNumber(unitPrice);
  const percent = toNumber(discountPercent) ?? 0;
  if (price === null) {
    return null;
  }
  return price * (1 - percent / 100);
};

/** Сумма строки до копеек от прайса, множителя и количества. Цену штуки заранее не округляем. */
export const lineDiscountedSum = (
  unitPrice: unknown,
  qty: unknown,
  discountPercent: unknown,
): number | null => {
  const price = toNumber(unitPrice);
  const count = toNumber(qty);
  const percent = toNumber(discountPercent) ?? 0;
  if (price === null || count === null) {
    return null;
  }
  return quantizeMoney(price * (1 - percent / 100) * count);
};

export const formatSignedPercent = (value: number): string => {
  const text = String(value).replace(".", ",").replace("-", "−");
  return `${text}%`;
};

/** Одно число, если разрешённые проценты равны, иначе «разная». */
export const discountPercentsLabel = (percents: number[]): string => {
  if (percents.length === 0) {
    return "";
  }
  const first = percents[0];
  return percents.every((value) => value === first) ? formatSignedPercent(first) : "разная";
};
