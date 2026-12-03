declare module "fontkit" {
  export interface Font {
    type: "TTF" | "WOFF" | "WOFF2";

    postscriptName: string;
    fullName: string;
    familyName: string;
    subfamilyName: string;
    copyright: string;
    version: number;

    unitsPerEm: number;
    ascent: number;
    descent: number;
    lineGap: number;
    underlinePosition: number;
    underlineThickness: number;
    italicAngle: number;
    capHeight: number;
    xHeight: number;
    bbox: BBOX;
    "OS/2": Os2Table;
    hhea: HHEA;
    COLR?: COLRTable;
    CPAL?: CPALTable;

    numGlyphs: number;
    characterSet: number[];
    availableFeatures: string[];
    variationAxes: Partial<
      Record<
        string,
        { name: string; min: number; default: number; max: number }
      >
    >;

    stringsForGlyph(gid: number): string[];
    glyphForCodePoint(codePoint: number): Glyph;
    hasGlyphForCodePoint(codePoint: number): boolean;
    glyphsForString(string: string): Glyph[];
    widthOfGlyph(glyph_id: number): number;
    layout(
      string: string,
      features?: string[] | Record<string, boolean>,
      script?: string,
      language?: string,
      direction?: string,
    ): GlyphRun;
    getGlyph(glyphId: number, codePoints?: number[]): Glyph;
    getAvailableFeatures(script: string | string[], language: string): string[];
    createSubset(): Subset;
    getVariation(settings: object | string): Font;
    getFont(name: string): Font;
    getName(key: string, lang: string): string | null;
    setDefaultLanguage(lang: string): void;
  }

  export interface GlyphRun {
    glyphs: Glyph[];
    positions: GlyphPosition[];
    script: string;
    language: string;
    direction: string;
    features: Record<string, boolean>;
    advanceWidth: number;
    advanceHeight: number;
    bbox: BBOX;
  }

  export interface GlyphPosition {
    xAdvance: number;
    yAdvance: number;
    xOffset: number;
    yOffset: number;
  }

  export interface Glyph {
    id: number;
    codePoints: number[];
    path: Path;
    bbox: BBOX;
    cbox: BBOX;
    advanceWidth: number;
    isMark: boolean;
    isLigature: boolean;
    name: string;
  }

  export interface Path {
    commands: PathCommand[];
    bbox: BBOX;
    cbox: BBOX;
    toSVG(): string;
  }

  export interface PathCommand {
    command:
      | "moveTo"
      | "lineTo"
      | "quadraticCurveTo"
      | "bezierCurveTo"
      | "closePath";
    args: number[];
  }

  export interface BBOX {
    minX: number;
    minY: number;
    maxX: number;
    maxY: number;
    width: number;
    height: number;
  }

  export interface Os2Table {
    fsSelection: {
      italic: boolean;
      bold: boolean;
      regular: boolean;
      oblique: boolean;
    };
    fsType: {
      bitmapOnly: boolean;
      editable: boolean;
      noEmbedding: boolean;
      noSubsetting: boolean;
      viewOnly: boolean;
    };
    panose: number[];
    usWeightClass: number;
    yStrikeoutPosition: number;
    yStrikeoutSize: number;
  }

  export interface HHEA {
    version: number;
    ascent: number;
    descent: number;
    lineGap: number;
    advanceWidthMax: number;
    minLeftSideBearing: number;
    minRightSideBearing: number;
    xMaxExtent: number;
    caretSlopeRise: number;
    caretSlopeRun: number;
    caretOffset: number;
    metricDataFormat: number;
    numberOfMetrics: number;
  }

  export interface COLRTable {
    version: number;
    numBaseGlyphRecords: number;
    baseGlyphRecord: Array<{
      gid: number;
      firstLayerIndex: number;
      numLayers: number;
    }>;
    layerRecords: Array<{
      gid: number;
      paletteIndex: number;
    }>;
    numLayerRecords: number;
  }

  export interface CPALTable {
    version: number;
    numPaletteEntries: number;
    numPalettes: number;
    numColorRecords: number;
    colorRecords: Array<{
      red: number;
      green: number;
      blue: number;
      alpha: number;
    }>;
    colorRecordIndices: number[];
  }

  export interface Subset {
    includeGlyph(glyph: Glyph): boolean;
    encode(): Uint8Array;
  }

  export interface FontCollection {
    type: "TTC" | "DFont";
    getFont(name: string): Font | null;
    fonts: Font[];
  }

  export function create(
    buffer: Uint8Array,
    postscriptName?: string,
  ): Font | FontCollection;
}
