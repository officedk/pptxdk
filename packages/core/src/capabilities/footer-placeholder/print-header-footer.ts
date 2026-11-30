import { z } from "zod";

import {
  dateTimeFormatSchema,
  formatDateTime,
  type DateTimeFormat,
} from "#/capabilities/shared/date-time.ts";
import { registerPrintMaster } from "#/capabilities/shared/print-xml.ts";
import { xml10StringSchema } from "#/kernel/author-schemas.ts";
import {
  zodIssueField,
  bcp47LangSchema,
  CapabilityError,
  type DeckCapabilityBinding,
  type DeckEmitContext,
  type SlideCapabilityModule,
} from "#/kernel/capability.ts";
import { defineShowMechanism } from "#/kernel/pptx-read/index.ts";
import { xmlEscape } from "#/kernel/pptx-write/xml.ts";
import { referenceDateTimestamp } from "#/kernel/stage-options.ts";

import { printHeaderFooterImportHandler } from "./print-header-footer-import.ts";

/** Fixed text or an enabled native date field with format and language overrides. */
export type PrintDateTimeValue =
  | boolean
  | string
  | {
      readonly format?: DateTimeFormat | undefined;
      readonly lang?: string | undefined;
    };

/** Four independent print slots. A string enables its slot, including empty text. */
export type PrintHeaderFooter = {
  readonly header?: boolean | string | undefined;
  readonly footer?: boolean | string | undefined;
  readonly pageNumber?: boolean | undefined;
  readonly dateTime?: PrintDateTimeValue | undefined;
};

const printDateTimeValueSchema: z.ZodType<PrintDateTimeValue> = z.union([
  z.boolean(),
  xml10StringSchema,
  z
    .strictObject({
      format: dateTimeFormatSchema.optional(),
      lang: bcp47LangSchema.optional(),
    })
    .readonly(),
]);

export const printHeaderFooterSchema: z.ZodType<PrintHeaderFooter> = z
  .strictObject({
    header: z.union([z.boolean(), xml10StringSchema]).optional(),
    footer: z.union([z.boolean(), xml10StringSchema]).optional(),
    pageNumber: z.boolean().optional(),
    dateTime: printDateTimeValueSchema.optional(),
  })
  .readonly();

type Slot = keyof PrintHeaderFooter;
type PrintCorner = {
  readonly slot: Slot;
  readonly type: "hdr" | "dt" | "ftr" | "sldNum";
  readonly name: string;
  readonly index: number;
  readonly id: number;
  readonly bottom?: boolean;
  readonly right?: boolean;
};

function cornersFor(kind: "notes" | "handout"): readonly PrintCorner[] {
  const notes = kind === "notes";
  // A notes master reserves placeholder indices 2 and 3 for the slide image and notes body.
  return [
    { slot: "header", type: "hdr", name: "Header", index: 0, id: 4 },
    {
      slot: "dateTime",
      type: "dt",
      name: "Date",
      index: 1,
      id: 5,
      right: true,
    },
    {
      slot: "footer",
      type: "ftr",
      name: "Footer",
      index: notes ? 4 : 2,
      id: 6,
      bottom: true,
    },
    {
      slot: "pageNumber",
      type: "sldNum",
      name: "Number",
      index: notes ? 5 : 3,
      id: 7,
      bottom: true,
      right: true,
    },
  ];
}

function enabled(value: PrintDateTimeValue | undefined): boolean {
  return value !== undefined && value !== false;
}

function renderCorner(
  corner: PrintCorner,
  value: PrintDateTimeValue,
  lang: string,
  timestamp: number,
  createFieldId: () => string,
  kind: "notes" | "handout",
  slideNumber?: number,
): string {
  const index = corner.index === 0 ? "" : ` idx="${corner.index}"`;
  const size = kind === "notes" && corner.type === "dt" ? "" : ' sz="quarter"';
  const master = slideNumber === undefined;
  const shape = master
    ? `<p:spPr><a:xfrm><a:off x="${corner.right === true ? 4588200 : 0}" y="${corner.bottom === true ? 10233212 : 0}"/><a:ext cx="2971800" cy="458788"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>`
    : "<p:spPr/>";
  const textLang = typeof value === "object" ? (value.lang ?? lang) : lang;
  const runProps = `<a:rPr lang="${xmlEscape(textLang)}"/>`;
  let run = "";
  if (typeof value === "string") {
    run = `<a:r>${runProps}<a:t xml:space="preserve">${xmlEscape(value).replaceAll("\r", "&#13;")}</a:t></a:r>`;
  } else if (
    value !== false &&
    (corner.type === "dt" || corner.type === "sldNum")
  ) {
    const format =
      typeof value === "object"
        ? (value.format ?? "datetimeFigureOut")
        : "datetimeFigureOut";
    const type = corner.type === "sldNum" ? "slidenum" : format;
    const text =
      type === "slidenum"
        ? master
          ? "‹#›"
          : String(slideNumber)
        : formatDateTime(format, timestamp, textLang);
    run = `<a:fld id="${createFieldId()}" type="${type}">${runProps}<a:t>${xmlEscape(text)}</a:t></a:fld>`;
  }
  const textDefaults = master
    ? `<a:bodyPr/><a:lstStyle><a:lvl1pPr algn="${corner.right === true ? "r" : "l"}"><a:defRPr sz="1200"/></a:lvl1pPr></a:lstStyle>`
    : "<a:bodyPr/><a:lstStyle/>";
  return `<p:sp><p:nvSpPr><p:cNvPr id="${corner.id}" name="${corner.name} Placeholder"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="${corner.type}"${size}${index}/></p:nvPr></p:nvSpPr>${shape}<p:txBody>${textDefaults}<a:p>${run}<a:endParaRPr lang="${xmlEscape(textLang)}"/></a:p></p:txBody></p:sp>`;
}

export const bindPrintHeaderFooter: NonNullable<
  SlideCapabilityModule["bindDeck"]
> = (props, { theme, options }) => {
  const masters = (["notes", "handout"] as const).flatMap((kind) => {
    const slot = `${kind}HeaderFooter`;
    const value = props[slot];
    if (value === undefined) return [];
    const parsed = printHeaderFooterSchema.safeParse(value);
    if (!parsed.success) {
      throw new CapabilityError(
        "invalid-prop",
        `Deck.${slot} ${parsed.error.issues[0]?.message ?? "is invalid"}`,
        undefined,
        { field: zodIssueField(parsed.error.issues[0], slot) },
      );
    }
    return [{ kind, configuration: parsed.data }];
  });
  const lang = theme.textStyle.lang ?? "en-US";
  const timestamp = referenceDateTimestamp(options.referenceDate);

  const render: DeckCapabilityBinding = (context) => {
    for (const { kind, configuration } of masters) {
      const corners = cornersFor(kind);
      const headerFooter = `<p:hf ${corners.map(({ type, slot }) => `${type}="${enabled(configuration[slot]) ? "1" : "0"}"`).join(" ")}/>`;
      const render = (
        createFieldId: () => string,
        slideNumber?: number,
      ): string =>
        corners
          .map((corner) => {
            const value = configuration[corner.slot];
            if (
              value === undefined ||
              (slideNumber !== undefined && !enabled(value))
            )
              return "";
            return renderCorner(
              corner,
              value,
              lang,
              timestamp,
              createFieldId,
              kind,
              slideNumber,
            );
          })
          .join("");
      registerPrintMaster(
        context,
        theme.theme,
        kind,
        headerFooter,
        render(context.createTextFieldId),
        kind === "notes"
          ? (page) => render(page.createTextFieldId, page.slideNumber)
          : undefined,
      );
    }
  };
  return (context) => printHeaderFooterMechanism.emit(render, context);
};

/** Native notes and handout print masters share package plumbing while owning distinct slots. */
export const printHeaderFooterMechanism = defineShowMechanism({
  key: "print-header-footer",
  role: "show",
  emit: (model: DeckCapabilityBinding, context: DeckEmitContext) =>
    model(context),
  import: printHeaderFooterImportHandler,
});
