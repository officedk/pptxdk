import { type ScatterXLabelFormats } from "./workbook.ts";
import { type XmlElement, el } from "./xml-tree.ts";

export function strRef(formula: string, values: readonly string[]): XmlElement {
  return el(
    "c:strRef",
    null,
    el("c:f", null, formula),
    el(
      "c:strCache",
      null,
      el("c:ptCount", { val: values.length }),
      values.map((value, index) =>
        el("c:pt", { idx: index }, el("c:v", null, value)),
      ),
    ),
  );
}

export function numRef(
  formula: string,
  values: readonly (number | null | "#N/A")[],
  labelFormats?: ScatterXLabelFormats,
): XmlElement {
  const baseFormatCode = labelFormats?.baseFormatCode ?? "General";
  return el(
    "c:numRef",
    null,
    el("c:f", null, formula),
    el(
      "c:numCache",
      null,
      el("c:formatCode", null, baseFormatCode),
      el("c:ptCount", { val: values.length }),
      values.flatMap((value, index) =>
        value === null
          ? []
          : [
              el(
                "c:pt",
                {
                  idx: index,
                  formatCode:
                    labelFormats?.pointFormatCodes[index] === baseFormatCode
                      ? undefined
                      : labelFormats?.pointFormatCodes[index],
                },
                el("c:v", null, String(value)),
              ),
            ],
      ),
    ),
  );
}

/** Literal numeric data source; zero-observation custom error bars use zero points. */
export function numLit(values: readonly (number | null)[]): XmlElement {
  return el(
    "c:numLit",
    null,
    el("c:formatCode", null, "General"),
    el("c:ptCount", { val: values.length }),
    values.flatMap((value, index) =>
      value === null
        ? []
        : [el("c:pt", { idx: index }, el("c:v", null, String(value)))],
    ),
  );
}
