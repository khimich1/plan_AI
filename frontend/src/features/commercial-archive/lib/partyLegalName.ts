const ASCII_DIGITS_ONLY = /^[0-9]+$/;
const UNICODE_DIGITS_ONLY = /^\p{Nd}+$/u;
const CODE_TWO_DIGITS_DASH = /^[0-9]{2}-[0-9]+$/;
const CODE_0B_0V = /^0[бвbv]-[0-9]+$/;
const CODE_PREFIX_DASH = /^(?:tu|uz|su|ут|ut)-[0-9]+$/;
const LETTERS_THEN_SIX_DIGITS = /^\p{L}+[0-9]{6,}$/u;

export const strippedPartyName = (value: string | null | undefined): string =>
  (value ?? "").trim();

const digitsOnly = (text: string): boolean =>
  ASCII_DIGITS_ONLY.test(text) || UNICODE_DIGITS_ONLY.test(text);

const matchesKnown1cCodeForm = (text: string): boolean => {
  const folded = text.toLowerCase();
  return (
    CODE_TWO_DIGITS_DASH.test(text) ||
    CODE_0B_0V.test(folded) ||
    CODE_PREFIX_DASH.test(folded) ||
    (folded.startsWith("test-") && folded.length > 5) ||
    (!text.includes(" ") && LETTERS_THEN_SIX_DIGITS.test(text))
  );
};

export const isRejectedLegalName = (name: string | null | undefined): boolean => {
  const text = strippedPartyName(name);
  if (!text) {
    return true;
  }
  return digitsOnly(text) || matchesKnown1cCodeForm(text);
};

export const isBrokenDirectoryName = (
  name: string | null | undefined,
  inn?: string | null,
  code?: string | null,
): boolean => {
  const text = strippedPartyName(name);
  if (!text) {
    return false;
  }
  if (digitsOnly(text)) {
    return true;
  }
  const innText = strippedPartyName(inn);
  if (innText && text === innText) {
    return true;
  }
  const codeText = strippedPartyName(code);
  if (codeText && text.toLowerCase() === codeText.toLowerCase()) {
    return true;
  }
  return isRejectedLegalName(text);
};

export const typedTextEqualsFoundCode = (
  text: string | null | undefined,
  items: Array<{ code_1c?: string | null }>,
): boolean => {
  const needle = strippedPartyName(text).toLowerCase();
  if (!needle) {
    return false;
  }
  return items.some((item) => strippedPartyName(item.code_1c).toLowerCase() === needle);
};
