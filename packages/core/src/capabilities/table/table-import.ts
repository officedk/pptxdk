import {
  readClickLink,
  type ClickLinkReadResult,
} from "#/capabilities/shared/identity.ts";
import {
  emitPlaceholderUnbindDiagnostic,
  isPlaceholderGraphicFrameElement,
  readNvPrPlaceholder,
  readPlaceholderFrameBox,
  resolvePlaceholderImportClaim,
} from "#/capabilities/shared/placeholder-import.ts";
import {
  populateRichTextNode,
  promoteSingleParagraph,
  readRichTextBody,
} from "#/capabilities/shared/rich-text-import.ts";
import {
  readBlipFill,
  readDrawingColor,
  readGradientFill,
  readLineBorder,
} from "#/capabilities/shared/visual.ts";
import { type NativePlaceholderRef } from "#/kernel/capability.ts";
import { pxToEmu } from "#/kernel/drawing-units.ts";
import {
  A_NS,
  MAXIMUM_WRITABLE_EMU,
  P_NS,
  TABLE_NS_URI,
  emuToPx,
  readOoxmlBoxInsets,
  type ImportDiagnostic,
  type ImportLocation,
  type PptxPackage,
  type ShapeTreeImportContext,
  type ShapeTreeImportHandler,
  type ShapeTreeImportOutcome,
  type XmlElementCursor,
} from "#/kernel/pptx-read/index.ts";

import {
  createCellNode,
  createRowNode,
  createTableNode,
  type CellDeclarationProps,
  type CellNode,
  type RowNode,
  type TableCellStyle,
  type TableDeclarationProps,
  type TableStyle,
  type TableVerticalAlign,
} from "./table-declaration.ts";
import {
  graphicFrameLocksXmlSchema,
  nonVisualGraphicFrameIdSchema,
  tableTextStyleSchema,
  tblCellPrXmlSchema,
  tblCellXmlSchema,
  tblGridColXmlSchema,
  tblPrXmlSchema,
  tblRowXmlSchema,
} from "./table-schemas.ts";

type XmlElement = XmlElementCursor["element"];

const anchorToVerticalAlign: Readonly<
  Record<"t" | "ctr" | "b", TableVerticalAlign>
> = {
  t: "top",
  ctr: "middle",
  b: "bottom",
};

function directElementChild(
  parent: XmlElement,
  namespaceUri: string,
  localName: string,
): XmlElement | undefined {
  for (
    let child = parent.firstChild;
    child !== null;
    child = child.nextSibling
  ) {
    if (child.nodeType !== 1) continue;
    const el = child as XmlElement;
    if (
      (el.namespaceURI ?? "") === namespaceUri &&
      (el.localName ?? el.tagName) === localName
    ) {
      return el;
    }
  }
  return undefined;
}

/** Side-effect-free predicate matching `<p:graphicFrame>` elements containing DrawingML tables. */
export function isTableGraphicFrame(cursor: XmlElementCursor): boolean {
  const graphic = directElementChild(cursor.element, A_NS, "graphic");
  if (graphic === undefined) return false;
  const graphicData = directElementChild(graphic, A_NS, "graphicData");
  if (graphicData === undefined) return false;
  return graphicData.getAttribute("uri") === TABLE_NS_URI;
}

type RawGridCell = {
  readonly cursor: XmlElementCursor;
  readonly gridSpan?: number;
  readonly rowSpan?: number;
  readonly hMerge: boolean;
  readonly vMerge: boolean;
};

function consumeContinuationCell(tcCursor: XmlElementCursor): void {
  const txBody = tcCursor.child(A_NS, "txBody");
  if (txBody !== undefined) {
    txBody.ignoreEmptyChild(A_NS, "bodyPr");
    txBody.ignoreEmptyChild(A_NS, "lstStyle");
    for (const p of txBody.children(A_NS, "p")) {
      const endParaRPr = p.child(A_NS, "endParaRPr");
      if (endParaRPr !== undefined) {
        endParaRPr.consumeAttr("lang");
        endParaRPr.consumeAttr("dirty");
        endParaRPr.consumeAttr("smtClean");
      }
      p.suppressUnconsumed();
    }
    txBody.suppressUnconsumed();
  }
  tcCursor.ignoreEmptyChild(A_NS, "tcPr");
  tcCursor.suppressUnconsumed();
}

type BorderSideValue = NonNullable<TableCellStyle["border"]>;

function readCellBorderSide(
  tcPr: XmlElementCursor,
  side: "lnL" | "lnR" | "lnT" | "lnB",
  cellLocation: ImportLocation,
  diagnostics: ImportDiagnostic[],
): BorderSideValue | undefined {
  const ln = tcPr.child(A_NS, side);
  if (ln === undefined) return undefined;
  const parsed = readLineBorder(ln, cellLocation, diagnostics);
  if (parsed.noFill === true) {
    return "none";
  }
  if (parsed.borderColor !== undefined) {
    return {
      color: parsed.borderColor,
      ...(parsed.borderWidth === undefined
        ? {}
        : { width: parsed.borderWidth }),
      ...(parsed.borderStyle === undefined
        ? {}
        : { style: parsed.borderStyle }),
    };
  }
  return undefined;
}

function readCellProperties(
  tcPr: XmlElementCursor | undefined,
  pkg: PptxPackage,
  cellLocation: ImportLocation & { readonly xpath: string },
  diagnostics: ImportDiagnostic[],
): Partial<TableCellStyle> {
  const rawAttrs =
    tcPr?.attrsObject([
      "marL",
      "marR",
      "marT",
      "marB",
      "anchor",
      "vert",
      "horzOverflow",
      "anchorCtr",
    ]) ?? {};
  const insets = readOoxmlBoxInsets({
    rawAttrs,
    useDrawingDefaults: true,
    attrNames: { left: "marL", top: "marT", right: "marR", bottom: "marB" },
    elementXpath: tcPr?.xpath ?? cellLocation.xpath,
    location: cellLocation,
    diagnostics,
  });
  if (tcPr === undefined) return insets;

  const parsedAttrs = tblCellPrXmlSchema.safeParse(rawAttrs);
  let verticalAlign: TableVerticalAlign | undefined;

  if (!parsedAttrs.success) {
    diagnostics.push({
      code: "invalid-xml-value",
      category: "corrupt-input",
      disposition: "recovered",
      location: { ...cellLocation, xpath: tcPr.xpath },
      attributeOrElement: "a:tcPr",
      rawValue: JSON.stringify(rawAttrs),
    });
  } else {
    const attrs = parsedAttrs.data;
    if (attrs.anchor !== undefined) {
      verticalAlign = anchorToVerticalAlign[attrs.anchor];
    }
    if (attrs.vert !== undefined && attrs.vert !== "horz") {
      diagnostics.push({
        code: "unsupported-mechanism",
        category: "unsupported",
        disposition: "omitted",
        location: { ...cellLocation, xpath: `${tcPr.xpath}/@vert` },
        namespaceUri: "",
        localName: "vert",
        mechanismHint: `table-cell-vert:${attrs.vert}`,
      });
    }
  }

  const borderLeft = readCellBorderSide(tcPr, "lnL", cellLocation, diagnostics);
  const borderRight = readCellBorderSide(
    tcPr,
    "lnR",
    cellLocation,
    diagnostics,
  );
  const borderTop = readCellBorderSide(tcPr, "lnT", cellLocation, diagnostics);
  const borderBottom = readCellBorderSide(
    tcPr,
    "lnB",
    cellLocation,
    diagnostics,
  );

  let border: BorderSideValue | undefined;
  let individualBorders = false;
  if (
    borderLeft !== undefined &&
    borderRight !== undefined &&
    borderTop !== undefined &&
    borderBottom !== undefined
  ) {
    const leftKey = JSON.stringify(borderLeft);
    if (
      JSON.stringify(borderRight) === leftKey &&
      JSON.stringify(borderTop) === leftKey &&
      JSON.stringify(borderBottom) === leftKey
    ) {
      border = borderLeft;
    } else {
      individualBorders = true;
    }
  } else {
    individualBorders = true;
  }

  tcPr.ignoreEmptyChild(A_NS, "noFill");
  let background: TableCellStyle["background"];
  const solidFill = tcPr.child(A_NS, "solidFill");
  const gradFill =
    solidFill === undefined ? tcPr.child(A_NS, "gradFill") : undefined;
  const blipFill =
    solidFill === undefined && gradFill === undefined
      ? tcPr.child(A_NS, "blipFill")
      : undefined;
  if (solidFill !== undefined) {
    background = readDrawingColor(solidFill, cellLocation, diagnostics);
  } else if (gradFill !== undefined) {
    background = readGradientFill(gradFill, cellLocation, diagnostics);
  } else if (blipFill !== undefined) {
    const parsedBlip = readBlipFill(blipFill, pkg, cellLocation, diagnostics);
    if (parsedBlip !== undefined) {
      background = {
        image: parsedBlip.image,
        ...(parsedBlip.opacity === undefined
          ? {}
          : { opacity: parsedBlip.opacity }),
        ...(parsedBlip.fit === undefined ? {} : { fit: parsedBlip.fit }),
        ...(parsedBlip.position === undefined
          ? {}
          : { position: parsedBlip.position }),
      };
    }
  }

  return {
    ...(background === undefined ? {} : { background }),
    ...(border !== undefined
      ? { border }
      : individualBorders
        ? {
            ...(borderLeft === undefined ? {} : { borderLeft }),
            ...(borderRight === undefined ? {} : { borderRight }),
            ...(borderTop === undefined ? {} : { borderTop }),
            ...(borderBottom === undefined ? {} : { borderBottom }),
          }
        : {}),
    ...insets,
    ...(verticalAlign === undefined ? {} : { verticalAlign }),
  };
}

function readAnchorCell(
  tcCursor: XmlElementCursor,
  pkg: PptxPackage,
  colSpan: number,
  rowSpan: number,
  cellLocation: ImportLocation & {
    readonly slideIndex: number;
    readonly xpath: string;
  },
  diagnostics: ImportDiagnostic[],
): CellNode {
  const txBody = tcCursor.child(A_NS, "txBody");
  const tcPr = tcCursor.child(A_NS, "tcPr");
  const cellPropsStyle = readCellProperties(
    tcPr,
    pkg,
    cellLocation,
    diagnostics,
  );

  const paragraphs =
    txBody === undefined
      ? []
      : readRichTextBody(txBody, cellLocation, diagnostics).importedParagraphs;
  const promoted = promoteSingleParagraph(paragraphs);
  const cellTextStyle =
    promoted === undefined
      ? undefined
      : tableTextStyleSchema.safeParse(promoted.style);
  const mergedStyle: TableCellStyle = {
    ...cellPropsStyle,
    ...(cellTextStyle?.success ? cellTextStyle.data : {}),
  };

  const cellProps: CellDeclarationProps = {
    ...(colSpan > 1 ? { colSpan } : {}),
    ...(rowSpan > 1 ? { rowSpan } : {}),
    ...(Object.keys(mergedStyle).length === 0 ? {} : { style: mergedStyle }),
  };
  const cellNode = createCellNode(cellProps);
  if (cellTextStyle?.success) {
    if (promoted?.text !== undefined) cellNode.content(promoted.text);
  } else if (paragraphs.length > 0) {
    populateRichTextNode(cellNode, paragraphs);
  }
  return cellNode;
}

/**
 * Reads a Transitional `<p:graphicFrame>` containing a DrawingML `<a:tbl>` into an editable `TableNode`
 * preserving solved column widths, row heights, 2D merge ranges, cell borders/fills/padding, and rich text.
 */
export function readTableGraphicFrame(
  context: ShapeTreeImportContext,
): ShapeTreeImportOutcome {
  const { cursor, part, slideIndex } = context;
  const diagnostics: ImportDiagnostic[] = [];

  const nvGraphicFramePr = cursor.child(P_NS, "nvGraphicFramePr");
  if (nvGraphicFramePr === undefined) {
    diagnostics.push({
      code: "corrupt-part",
      category: "corrupt-input",
      disposition: "omitted",
      location: { part, xpath: cursor.xpath, slideIndex },
    });
    return { diagnostics };
  }

  let objectId: number | undefined;
  let objectName: string | undefined;
  let clickResult: ClickLinkReadResult | undefined;

  const cNvPr = nvGraphicFramePr.child(P_NS, "cNvPr");
  if (cNvPr !== undefined) {
    const rawCNvPr = cNvPr.attrsObject(["id", "name"]);
    const parsedCNvPr = nonVisualGraphicFrameIdSchema.safeParse(rawCNvPr);
    if (!parsedCNvPr.success) {
      diagnostics.push({
        code: "invalid-xml-value",
        category: "corrupt-input",
        disposition: "recovered",
        location: { part, xpath: cNvPr.xpath, slideIndex },
        attributeOrElement: "p:cNvPr",
        rawValue: JSON.stringify(rawCNvPr),
      });
    } else {
      objectId = parsedCNvPr.data.id;
      if (
        parsedCNvPr.data.name !== undefined &&
        parsedCNvPr.data.name.trim() !== ""
      ) {
        objectName = parsedCNvPr.data.name;
      }
    }
    const hlinkClick = cNvPr.child(A_NS, "hlinkClick");
    if (hlinkClick !== undefined) {
      clickResult = readClickLink(hlinkClick, context, {
        ...(objectId === undefined ? {} : { objectId }),
        ...(objectName === undefined ? {} : { objectName }),
      });
      diagnostics.push(...clickResult.diagnostics);
    }
    cNvPr.ignoreEmptyChild(A_NS, "extLst");
  }

  const cNvGraphicFramePr = nvGraphicFramePr.child(P_NS, "cNvGraphicFramePr");
  if (cNvGraphicFramePr !== undefined) {
    const locks = cNvGraphicFramePr.child(A_NS, "graphicFrameLocks");
    if (locks !== undefined) {
      const rawLocks = locks.attrsObject([
        "noGrp",
        "noDrilldown",
        "noSelect",
        "noChangeAspect",
        "noMove",
        "noResize",
      ]);
      graphicFrameLocksXmlSchema.safeParse(rawLocks);
    }
  }
  const tableLocation: ImportLocation = {
    part,
    xpath: cursor.xpath,
    slideIndex,
    ...(objectId === undefined ? {} : { objectId }),
    ...(objectName === undefined ? {} : { objectName }),
  };

  const nvPr = nvGraphicFramePr.child(P_NS, "nvPr");
  const phResult = readNvPrPlaceholder(nvPr, tableLocation, diagnostics);
  if (phResult.kind === "error") {
    return { diagnostics };
  }
  const nativeRef: NativePlaceholderRef | undefined =
    phResult.kind === "ok" ? phResult.nativeRef : undefined;
  const claim =
    nativeRef === undefined
      ? undefined
      : resolvePlaceholderImportClaim({
          context,
          nativeRef,
          objectKind: "table",
        });
  const matchedKey = claim?.bound === true ? claim.key : undefined;
  const unboundPlaceholder = claim !== undefined && !claim.bound;

  const frameBox = readPlaceholderFrameBox(
    cursor.child(P_NS, "xfrm") ?? cursor.child(A_NS, "xfrm"),
    claim,
    tableLocation,
    diagnostics,
  );
  if (frameBox === undefined) {
    return { diagnostics };
  }
  const insideGroup = context.mapBox !== undefined;
  const transform = context.mapBox?.(frameBox) ?? frameBox;
  const frameWidthEmu = pxToEmu(transform.width);
  const frameHeightEmu = pxToEmu(transform.height);
  // The same group transform that moves the frame also scales its native tracks.
  const scaleX = insideGroup ? transform.width / frameBox.width : 1;
  const scaleY = insideGroup ? transform.height / frameBox.height : 1;

  const graphic = cursor.child(A_NS, "graphic");
  const graphicData = graphic?.child(A_NS, "graphicData");
  if (graphicData !== undefined) {
    graphicData.consumeAttr("uri");
  }
  const tbl = graphicData?.child(A_NS, "tbl");
  if (tbl === undefined) {
    diagnostics.push({
      code: "corrupt-part",
      category: "corrupt-input",
      disposition: "omitted",
      location: tableLocation,
    });
    return { diagnostics };
  }

  const tblPr = tbl.child(A_NS, "tblPr");
  if (tblPr !== undefined) {
    const rawTblPr = tblPr.attrsObject([
      "firstRow",
      "firstCol",
      "lastRow",
      "lastCol",
      "bandRow",
      "bandCol",
      "rtl",
    ]);
    const parsedTblPr = tblPrXmlSchema.safeParse(rawTblPr);
    if (!parsedTblPr.success) {
      diagnostics.push({
        code: "invalid-xml-value",
        category: "corrupt-input",
        disposition: "recovered",
        location: { ...tableLocation, xpath: tblPr.xpath },
        attributeOrElement: "a:tblPr",
        rawValue: JSON.stringify(rawTblPr),
      });
    }
    tblPr.ignoreEmptyChild(A_NS, "noFill");
    const tableStyleId = tblPr.child(A_NS, "tableStyleId");
    if (tableStyleId !== undefined) {
      const styleIdText = tableStyleId.textContent.trim();
      diagnostics.push({
        code: "unsupported-mechanism",
        category: "unsupported",
        disposition: "omitted",
        location: { ...tableLocation, xpath: tableStyleId.xpath },
        namespaceUri: A_NS,
        localName: "tableStyleId",
        ...(styleIdText === "" ? {} : { mechanismHint: styleIdText }),
      });
      tableStyleId.suppressUnconsumed();
    }
  }

  const tblGrid = tbl.child(A_NS, "tblGrid");
  if (tblGrid === undefined) {
    diagnostics.push({
      code: "corrupt-part",
      category: "corrupt-input",
      disposition: "omitted",
      location: { ...tableLocation, xpath: tbl.xpath },
    });
    return { diagnostics };
  }

  const gridCols = tblGrid.children(A_NS, "gridCol");
  if (gridCols.length === 0) {
    diagnostics.push({
      code: "corrupt-part",
      category: "corrupt-input",
      disposition: "omitted",
      location: { ...tableLocation, xpath: tblGrid.xpath },
    });
    return { diagnostics };
  }

  const columnWidths: number[] = [];
  let totalWidthEmu = 0;
  for (const gridCol of gridCols) {
    const rawCol = gridCol.attrsObject(["w"]);
    const parsedCol = tblGridColXmlSchema.safeParse(rawCol);
    const width = parsedCol.success ? emuToPx(parsedCol.data.w) * scaleX : NaN;
    const widthEmu = pxToEmu(width);
    if (!(widthEmu >= 1 && widthEmu <= MAXIMUM_WRITABLE_EMU)) {
      diagnostics.push({
        code: "invalid-xml-value",
        category: "corrupt-input",
        disposition: "omitted",
        location: { ...tableLocation, xpath: gridCol.xpath },
        attributeOrElement: "a:gridCol/@w",
        rawValue: rawCol["w"] ?? "",
      });
      if (context.mapBox !== undefined) {
        tbl.suppressUnconsumed();
        for (const column of gridCols) column.suppressUnconsumed();
      }
      return { diagnostics };
    }
    totalWidthEmu += widthEmu;
    columnWidths.push(emuToPx(widthEmu));
  }
  if (totalWidthEmu > MAXIMUM_WRITABLE_EMU) {
    diagnostics.push({
      code: "invalid-xml-value",
      category: "corrupt-input",
      disposition: "omitted",
      location: { ...tableLocation, xpath: tblGrid.xpath },
      attributeOrElement: "a:tblGrid",
      rawValue: String(totalWidthEmu),
    });
    if (context.mapBox !== undefined) tbl.suppressUnconsumed();
    return { diagnostics };
  }

  const trCursors = tbl.children(A_NS, "tr");
  if (trCursors.length === 0) {
    diagnostics.push({
      code: "corrupt-part",
      category: "corrupt-input",
      disposition: "omitted",
      location: { ...tableLocation, xpath: tbl.xpath },
    });
    return { diagnostics };
  }

  const rowHeights: number[] = [];
  let totalHeightEmu = 0;
  for (const trCursor of trCursors) {
    const rawRow = trCursor.attrsObject(["h"]);
    const parsedRow = tblRowXmlSchema.safeParse(rawRow);
    const height = parsedRow.success ? emuToPx(parsedRow.data.h) * scaleY : NaN;
    const heightEmu = pxToEmu(height);
    if (!(heightEmu >= 1 && heightEmu <= MAXIMUM_WRITABLE_EMU)) {
      diagnostics.push({
        code: "invalid-xml-value",
        category: "corrupt-input",
        disposition: "omitted",
        location: { ...tableLocation, xpath: trCursor.xpath },
        attributeOrElement: "a:tr/@h",
        rawValue: rawRow["h"] ?? "",
      });
      if (context.mapBox !== undefined) {
        for (const row of trCursors) row.suppressUnconsumed();
      }
      return { diagnostics };
    }
    totalHeightEmu += heightEmu;
    rowHeights.push(emuToPx(heightEmu));

    if (totalHeightEmu > MAXIMUM_WRITABLE_EMU) {
      diagnostics.push({
        code: "invalid-xml-value",
        category: "corrupt-input",
        disposition: "omitted",
        location: { ...tableLocation, xpath: tbl.xpath },
        attributeOrElement: "a:tbl",
        rawValue: String(totalHeightEmu),
      });
      if (context.mapBox !== undefined) {
        for (const row of trCursors) row.suppressUnconsumed();
      }
      return { diagnostics };
    }
  }

  const rawGrid: RawGridCell[][] = [];
  for (const trCursor of trCursors) {
    const tcCursors = trCursor.children(A_NS, "tc");
    if (tcCursors.length !== columnWidths.length) {
      diagnostics.push({
        code: "corrupt-part",
        category: "corrupt-input",
        disposition: "omitted",
        location: { ...tableLocation, xpath: trCursor.xpath },
      });
      return { diagnostics };
    }

    const rowCells: RawGridCell[] = [];
    for (const tcCursor of tcCursors) {
      const rawCell = tcCursor.attrsObject([
        "gridSpan",
        "rowSpan",
        "hMerge",
        "vMerge",
      ]);
      const parsedCell = tblCellXmlSchema.safeParse(rawCell);
      if (!parsedCell.success) {
        diagnostics.push({
          code: "invalid-xml-value",
          category: "corrupt-input",
          disposition: "recovered",
          location: { ...tableLocation, xpath: tcCursor.xpath },
          attributeOrElement: "a:tc",
          rawValue: JSON.stringify(rawCell),
        });
        rowCells.push({ cursor: tcCursor, hMerge: false, vMerge: false });
      } else {
        rowCells.push({
          cursor: tcCursor,
          ...(parsedCell.data.gridSpan === undefined
            ? {}
            : { gridSpan: parsedCell.data.gridSpan }),
          ...(parsedCell.data.rowSpan === undefined
            ? {}
            : { rowSpan: parsedCell.data.rowSpan }),
          hMerge: parsedCell.data.hMerge ?? false,
          vMerge: parsedCell.data.vMerge ?? false,
        });
      }
    }
    rawGrid.push(rowCells);
  }

  const numRows = rawGrid.length;
  const numCols = columnWidths.length;
  const occupied = Array.from({ length: numRows }, () =>
    Array.from({ length: numCols }, () => false),
  );
  const rowNodes: RowNode[] = [];

  for (let r = 0; r < numRows; r += 1) {
    const rowNode = createRowNode({ style: { height: rowHeights[r]! } });
    for (let c = 0; c < numCols; c += 1) {
      const rawCell = rawGrid[r]![c]!;
      if (occupied[r]![c]) {
        consumeContinuationCell(rawCell.cursor);
        continue;
      }

      if (rawCell.hMerge || rawCell.vMerge) {
        diagnostics.push({
          code: "invalid-xml-value",
          category: "corrupt-input",
          disposition: "recovered",
          location: { ...tableLocation, xpath: rawCell.cursor.xpath },
          attributeOrElement: rawCell.hMerge ? "a:tc/@hMerge" : "a:tc/@vMerge",
          rawValue: "1",
        });
      }

      let contiguousH = 0;
      while (
        c + 1 + contiguousH < numCols &&
        rawGrid[r]![c + 1 + contiguousH]!.hMerge &&
        !rawGrid[r]![c + 1 + contiguousH]!.vMerge
      ) {
        contiguousH += 1;
      }
      let contiguousV = 0;
      while (
        r + 1 + contiguousV < numRows &&
        rawGrid[r + 1 + contiguousV]![c]!.vMerge &&
        !rawGrid[r + 1 + contiguousV]![c]!.hMerge
      ) {
        contiguousV += 1;
      }

      const maxColSpan = numCols - c;
      const maxRowSpan = numRows - r;
      if (
        (rawCell.gridSpan !== undefined && rawCell.gridSpan > maxColSpan) ||
        (rawCell.rowSpan !== undefined && rawCell.rowSpan > maxRowSpan)
      ) {
        diagnostics.push({
          code: "invalid-xml-value",
          category: "corrupt-input",
          disposition: "recovered",
          location: { ...tableLocation, xpath: rawCell.cursor.xpath },
          attributeOrElement: "a:tc",
        });
      }

      const colSpan = Math.min(
        maxColSpan,
        Math.max(rawCell.gridSpan ?? 1, contiguousH + 1),
      );
      const rowSpan = Math.min(
        maxRowSpan,
        Math.max(rawCell.rowSpan ?? 1, contiguousV + 1),
      );

      for (let rr = r; rr < r + rowSpan; rr += 1) {
        for (let cc = c; cc < c + colSpan; cc += 1) {
          occupied[rr]![cc] = true;
        }
      }

      const cellNode = readAnchorCell(
        rawCell.cursor,
        context.package,
        colSpan,
        rowSpan,
        { ...tableLocation, slideIndex, xpath: rawCell.cursor.xpath },
        diagnostics,
      );
      rowNode.append(cellNode);
    }
    rowNodes.push(rowNode);
  }

  const columns = columnWidths as unknown as readonly [number, ...number[]];
  const frameSize =
    insideGroup &&
    (frameWidthEmu !== totalWidthEmu || frameHeightEmu !== totalHeightEmu)
      ? { width: transform.width, height: transform.height }
      : undefined;
  const tableStyle: TableStyle = {
    position: "absolute",
    left: transform.x,
    top: transform.y,
    // The mapped frame can differ from the sum of its native tracks.
    width: insideGroup
      ? columnWidths.reduce((sum, width) => sum + width, 0)
      : transform.width,
    height: insideGroup
      ? rowHeights.reduce((sum, height) => sum + height, 0)
      : transform.height,
  };
  const tableProps: TableDeclarationProps = {
    ...(objectName === undefined ? {} : { name: objectName }),
    ...(matchedKey === undefined ? {} : { placeholder: matchedKey }),
    ...(clickResult?.link === undefined ? {} : { link: clickResult.link }),
    columns,
    ...(frameSize === undefined ? {} : { frameSize }),
    style: tableStyle,
  };
  if (unboundPlaceholder) {
    emitPlaceholderUnbindDiagnostic({
      diagnostics,
      location: tableLocation,
      retainedAs: "table",
    });
  }
  const tableNode = createTableNode(tableProps);
  tableNode.append(...rowNodes);

  if (
    clickResult?.deferredSlideLink !== undefined &&
    context.registerDeferredSlideLink !== undefined
  ) {
    const deferred = clickResult.deferredSlideLink;
    context.registerDeferredSlideLink({
      ...deferred,
      apply(targetSlideId: string) {
        tableNode.set({ link: { id: targetSlideId } });
      },
    });
  }

  return {
    node: tableNode,
    ...(insideGroup ? { bounds: transform } : {}),
    diagnostics,
  };
}

/** Shape-tree import handler wired into `tableMechanism` for free DrawingML `<a:tbl>` graphicFrames. */
export const tableImportHandler: ShapeTreeImportHandler = {
  target: "shape-tree",
  localName: "graphicFrame",
  matches: (cursor) =>
    isTableGraphicFrame(cursor) && !isPlaceholderGraphicFrameElement(cursor),
  read: readTableGraphicFrame,
  groupMember: true,
};

/** Shape-tree import handler wired into `tablePlaceholderMechanism` for placeholder-bound `<a:tbl>` graphicFrames. */
export const tablePlaceholderImportHandler: ShapeTreeImportHandler = {
  target: "shape-tree",
  localName: "graphicFrame",
  matches: (cursor) =>
    isTableGraphicFrame(cursor) && isPlaceholderGraphicFrameElement(cursor),
  read: readTableGraphicFrame,
};
