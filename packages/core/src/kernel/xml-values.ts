import { z } from "zod";

export const xml10StringSchema = z.string().refine(
  (value) => {
    for (const character of value) {
      const codePoint = character.codePointAt(0);
      if (
        codePoint !== undefined &&
        codePoint !== 0x9 &&
        codePoint !== 0xa &&
        codePoint !== 0xd &&
        (codePoint < 0x20 ||
          (codePoint >= 0xd800 && codePoint <= 0xdfff) ||
          codePoint === 0xfffe ||
          codePoint === 0xffff)
      ) {
        return false;
      }
    }
    return true;
  },
  {
    message: "String contains characters not allowed in XML 1.0",
    params: { code: "invalid-xml-character" },
  },
);
