import type {
  EmittedSlideLayoutSpec,
  EmittedSlideMasterSpec,
  MastersEmitDriver,
  PptxRelationship,
} from "#/kernel/capability.ts";
import { shapeTreeXml } from "#/kernel/pptx-write/shape-tree.ts";
import {
  assertXml10Characters,
  effectiveThemeWithOverride,
  colorMapAttributesXml,
  colorMapOverrideXml,
  hasThemeOverrideContent,
  layoutXml,
  masterXml,
  namespaces,
  pxToEmu,
  themeOverrideXml,
  themeOverrideContentType,
  themeOverridePartTemplate,
  themeXml,
  xmlDocument,
  xmlEscape,
} from "#/kernel/pptx-write/xml.ts";
import {
  createThemeContext,
  defaultTheme,
  type ColorMapOverride,
  type Theme,
  type ThemeOverride,
} from "#/kernel/theme.ts";

const minimumSlideLayoutId = 2_147_483_648;
const extendedPropertiesNamespace =
  "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties";
const extendedPropertiesRelationshipType =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties";
const extendedPropertiesContentType =
  "application/vnd.openxmlformats-officedocument.extended-properties+xml";
const defaultApplicationName = "pptxdk (https://github.com/officedk/pptxdk)";

function relationships(
  entries: readonly {
    id: string;
    type: string;
    target: string;
    targetMode?: "External";
  }[],
): string {
  return xmlDocument(
    `<Relationships xmlns="${namespaces.relationships}">${entries
      .map(
        ({ id, type, target, targetMode }) =>
          `<Relationship Id="${xmlEscape(id)}" Type="${xmlEscape(type)}" Target="${xmlEscape(target)}"${targetMode === undefined ? "" : ` TargetMode="${xmlEscape(targetMode)}"`}/>`,
      )
      .join("")}</Relationships>`,
  );
}

export type PptxPackageResource = {
  readonly name: string;
  readonly bytes: Uint8Array;
  readonly extension: string;
  readonly contentType: string;
};

export type {
  EmittedSlideLayoutSpec,
  EmittedSlideMasterSpec,
  MastersEmitDriver,
  PptxRelationship,
};

export type PptxPackagePart = {
  readonly path: string;
  readonly content: string | Uint8Array;
  readonly contentType: string;
};

export type PptxPackageRelationshipSet = {
  readonly sourcePath: string;
  readonly relationships: readonly PptxRelationship[];
};

const defaultEmittedMasters: readonly EmittedSlideMasterSpec[] = [
  {
    key: "master-1",
    name: "Office Theme",
    layouts: [
      {
        key: "layout-1",
        name: "Blank",
        type: "blank",
        preserve: true,
      },
    ],
  },
];

function contentTypes(
  masterCount: number,
  layoutCount: number,
  themeCount: number,
  themeOverridePaths: readonly string[],
  slideCount: number,
  resources: readonly PptxPackageResource[],
  packageParts: readonly PptxPackagePart[],
  hasCoreProperties: boolean,
): string {
  const overrides = [
    [
      "/ppt/presentation.xml",
      "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
    ],
    ...Array.from({ length: masterCount }, (_, index) => [
      `/ppt/slideMasters/slideMaster${index + 1}.xml`,
      "application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml",
    ]),
    ...Array.from({ length: layoutCount }, (_, index) => [
      `/ppt/slideLayouts/slideLayout${index + 1}.xml`,
      "application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml",
    ]),
    ...Array.from({ length: themeCount }, (_, index) => [
      `/ppt/theme/theme${index + 1}.xml`,
      "application/vnd.openxmlformats-officedocument.theme+xml",
    ]),
    ...themeOverridePaths.map((path) => [`/${path}`, themeOverrideContentType]),
    ...Array.from({ length: slideCount }, (_, index) => [
      `/ppt/slides/slide${index + 1}.xml`,
      "application/vnd.openxmlformats-officedocument.presentationml.slide+xml",
    ]),
    ...(hasCoreProperties
      ? [
          [
            "/docProps/core.xml",
            "application/vnd.openxmlformats-package.core-properties+xml",
          ],
        ]
      : []),
    ["/docProps/app.xml", extendedPropertiesContentType],
    ...packageParts.map((part) => [`/${part.path}`, part.contentType]),
  ];
  const defaults = new Map<string, string>([
    ["rels", "application/vnd.openxmlformats-package.relationships+xml"],
    ["xml", "application/xml"],
  ]);
  for (const resource of resources) {
    defaults.set(resource.extension, resource.contentType);
  }
  return xmlDocument(
    `<Types xmlns="${namespaces.contentTypes}">${[...defaults]
      .map(
        ([extension, contentType]) =>
          `<Default Extension="${xmlEscape(extension)}" ContentType="${xmlEscape(contentType)}"/>`,
      )
      .join("")}${overrides
      .map(
        ([partName, contentType]) =>
          `<Override PartName="${xmlEscape(partName!)}" ContentType="${xmlEscape(contentType!)}"/>`,
      )
      .join("")}</Types>`,
  );
}

function slide(
  slideId: string,
  shapeXml: string,
  slideXml: string,
  backgroundXml: string,
  hidden: boolean,
  showMasterPlaceholderAnimations?: boolean,
  colorMapOverride?: ColorMapOverride,
  showMasterShapes?: boolean,
  name?: string,
  colorMapOvrXml: string = colorMapOverrideXml(colorMapOverride),
): string {
  const showMasterSpAttr =
    showMasterShapes === false ? ' showMasterSp="0"' : "";
  const showMasterPhAnimAttr =
    showMasterPlaceholderAnimations === undefined
      ? ""
      : ` showMasterPhAnim="${showMasterPlaceholderAnimations ? "1" : "0"}"`;
  return xmlDocument(
    `<p:sld xmlns:a="${namespaces.a}" xmlns:r="${namespaces.r}" xmlns:p="${namespaces.p}"${showMasterSpAttr}${showMasterPhAnimAttr}${hidden ? ' show="0"' : ""}><p:cSld name="${xmlEscape(name ?? slideId)}">${backgroundXml}${shapeTreeXml(shapeXml)}</p:cSld>${colorMapOvrXml}${slideXml}</p:sld>`,
  );
}

function coreProperties(title: string): string {
  return xmlDocument(
    `<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>${xmlEscape(title)}</dc:title></cp:coreProperties>`,
  );
}

// Emit only <Application>; ECMA-376 restricts <AppVersion> to XX.YYYY numeric form.
function extendedProperties(): string {
  return xmlDocument(
    `<Properties xmlns="${extendedPropertiesNamespace}"><Application>${xmlEscape(defaultApplicationName)}</Application></Properties>`,
  );
}

/**
 * Every master owns its theme part. PowerPoint rejects a package in which two masters share one
 * theme part, even when the theme values are identical.
 */
export function masterThemePartCount(
  mastersInput: readonly EmittedSlideMasterSpec[] | undefined,
): number {
  return mastersInput !== undefined && mastersInput.length > 0
    ? mastersInput.length
    : defaultEmittedMasters.length;
}

export function pptxParts(
  allocatePartPath: (template: string) => string,
  size: { readonly width: number; readonly height: number },
  slides: readonly {
    readonly id: string;
    readonly name?: string;
    readonly layoutKey?: string;
    readonly colorMapOverride?: ColorMapOverride;
    readonly themeOverride?: ThemeOverride;
    readonly hidden?: boolean;
    readonly showMasterPlaceholderAnimations?: boolean;
    readonly showMasterShapes?: boolean;
    readonly shapeXml: string;
    readonly backgroundXml?: string;
    readonly slideXml?: string;
    readonly relationships: readonly PptxRelationship[];
  }[],
  resources: readonly PptxPackageResource[] = [],
  packageParts: readonly PptxPackagePart[] = [],
  packageRelationships: readonly PptxPackageRelationshipSet[] = [],
  presentationContent: {
    readonly beforeSlides?: string;
    readonly afterNotesSize?: string;
  } = {},
  presentationAttributes: readonly { name: string; value: string }[] = [],
  themeValue: Theme = defaultTheme,
  title?: string,
  sectionXml: string = "",
  mastersInput?: readonly EmittedSlideMasterSpec[],
  mastersEmitDriver?: MastersEmitDriver,
): Record<string, string | Uint8Array> {
  const masters =
    mastersInput !== undefined && mastersInput.length > 0
      ? mastersInput
      : defaultEmittedMasters;

  // Allocate globally unique >= 2147483648 identifiers across every master and layout.
  let nextMasterLayoutId = minimumSlideLayoutId;
  let globalLayoutNumber = 0;
  const emittedThemeParts: {
    readonly partPath: string;
    readonly xml: string;
  }[] = [];
  const emittedThemeOverrideParts: {
    readonly partPath: string;
    readonly xml: string;
  }[] = [];

  const allocateThemePart = (
    masterTheme: Theme,
  ): { readonly partPath: string; readonly relTarget: string } => {
    const themeNumber = emittedThemeParts.length + 1;
    const partPath = `ppt/theme/theme${themeNumber}.xml`;
    emittedThemeParts.push({
      partPath,
      xml:
        mastersEmitDriver !== undefined
          ? mastersEmitDriver.emitTheme(masterTheme)
          : themeXml(masterTheme),
    });
    return {
      partPath,
      relTarget: `../theme/theme${themeNumber}.xml`,
    };
  };

  const allocateThemeOverridePart = (
    override: ThemeOverride,
    baseTheme: Theme,
  ): string => {
    const partPath = allocatePartPath(themeOverridePartTemplate);
    emittedThemeOverrideParts.push({
      partPath,
      xml:
        mastersEmitDriver !== undefined
          ? mastersEmitDriver.emitThemeOverride(override, baseTheme)
          : themeOverrideXml(override, baseTheme),
    });
    return `../${partPath.slice("ppt/".length)}`;
  };

  const allocatedMasters = masters.map((spec, masterIndex) => {
    const masterNumber = masterIndex + 1;
    const masterId = nextMasterLayoutId++;
    const masterPart = `ppt/slideMasters/slideMaster${masterNumber}.xml`;
    const masterTheme = spec.theme ?? themeValue;
    const themeAllocation = allocateThemePart(masterTheme);
    const layouts = spec.layouts.map((layoutSpec, layoutIndex) => {
      const layoutNumber = ++globalLayoutNumber;
      const layoutId = nextMasterLayoutId++;
      const layoutPart = `ppt/slideLayouts/slideLayout${layoutNumber}.xml`;
      const themeOverrideTarget = hasThemeOverrideContent(
        layoutSpec.themeOverride,
      )
        ? allocateThemeOverridePart(layoutSpec.themeOverride!, masterTheme)
        : undefined;
      return {
        spec: layoutSpec,
        layoutNumber,
        layoutId,
        layoutPart,
        masterRelId: `rId${layoutIndex + 1}`,
        themeOverrideTarget,
      };
    });
    return {
      spec,
      masterNumber,
      masterId,
      masterPart,
      masterTheme,
      themeRelTarget: themeAllocation.relTarget,
      presentationRelId: `rId${masterNumber}`,
      layouts,
    };
  });

  const layoutPartByKey = new Map<string, string>();
  const masterThemeByLayoutKey = new Map<string, Theme>();
  for (const allocatedMaster of allocatedMasters) {
    for (const allocatedLayout of allocatedMaster.layouts) {
      layoutPartByKey.set(allocatedLayout.spec.key, allocatedLayout.layoutPart);
      masterThemeByLayoutKey.set(
        allocatedLayout.spec.key,
        effectiveThemeWithOverride(
          allocatedMaster.masterTheme,
          allocatedLayout.spec.themeOverride,
        ),
      );
    }
  }
  const fallbackLayoutPart =
    allocatedMasters[0]?.layouts[0]?.layoutPart ??
    "ppt/slideLayouts/slideLayout1.xml";
  const fallbackMasterTheme = allocatedMasters[0]?.masterTheme ?? themeValue;

  const slideThemeOverrideTargets = slides.map((slideSpec) => {
    if (!hasThemeOverrideContent(slideSpec.themeOverride)) return undefined;
    const baseTheme =
      (slideSpec.layoutKey === undefined
        ? undefined
        : masterThemeByLayoutKey.get(slideSpec.layoutKey)) ??
      fallbackMasterTheme;
    return allocateThemeOverridePart(slideSpec.themeOverride!, baseTheme);
  });

  const masterRelationships: PptxRelationship[] = allocatedMasters.map(
    ({ masterNumber, presentationRelId }) => ({
      id: presentationRelId,
      type: `${namespaces.r}/slideMaster`,
      target: `slideMasters/slideMaster${masterNumber}.xml`,
    }),
  );
  const masterIdsXml = allocatedMasters
    .map(
      ({ masterId, presentationRelId }) =>
        `<p:sldMasterId id="${masterId}" r:id="${presentationRelId}"/>`,
    )
    .join("");

  const slideRelStart = allocatedMasters.length + 1;
  const slideRelationships = slides.map((_, index) => ({
    id: `rId${slideRelStart + index}`,
    type: `${namespaces.r}/slide`,
    target: `slides/slide${index + 1}.xml`,
  }));
  const slideIds = slides
    .map(
      (_, index) =>
        `<p:sldId id="${256 + index}" r:id="rId${slideRelStart + index}"/>`,
    )
    .join("");
  const slideIdListXml =
    slides.length === 0 ? "" : `<p:sldIdLst>${slideIds}</p:sldIdLst>`;
  const presentationAttributeXml = presentationAttributes
    .map(({ name, value }) => ` ${name}="${xmlEscape(value)}"`)
    .join("");
  const extraPresentationRelationships =
    packageRelationships.find(
      ({ sourcePath }) => sourcePath === "ppt/presentation.xml",
    )?.relationships ?? [];
  const presentation = xmlDocument(
    `<p:presentation xmlns:a="${namespaces.a}" xmlns:r="${namespaces.r}" xmlns:p="${namespaces.p}"${presentationAttributeXml}><p:sldMasterIdLst>${masterIdsXml}</p:sldMasterIdLst>${presentationContent.beforeSlides ?? ""}${slideIdListXml}<p:sldSz cx="${pxToEmu(size.width)}" cy="${pxToEmu(size.height)}"/><p:notesSz cx="7560000" cy="10692000"/>${presentationContent.afterNotesSize ?? ""}${sectionXml}</p:presentation>`,
  );
  const rootRelationships: { id: string; type: string; target: string }[] = [
    {
      id: "rId1",
      type: `${namespaces.r}/officeDocument`,
      target: "ppt/presentation.xml",
    },
  ];
  if (title !== undefined) {
    rootRelationships.push({
      id: `rId${rootRelationships.length + 1}`,
      type: "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties",
      target: "docProps/core.xml",
    });
  }
  rootRelationships.push({
    id: `rId${rootRelationships.length + 1}`,
    type: extendedPropertiesRelationshipType,
    target: "docProps/app.xml",
  });
  const parts: Record<string, string | Uint8Array> = {
    "[Content_Types].xml": contentTypes(
      allocatedMasters.length,
      globalLayoutNumber,
      emittedThemeParts.length,
      emittedThemeOverrideParts.map(({ partPath }) => partPath),
      slides.length,
      resources,
      packageParts,
      title !== undefined,
    ),
    "_rels/.rels": relationships(rootRelationships),
    "ppt/presentation.xml": presentation,
    "ppt/_rels/presentation.xml.rels": relationships([
      ...masterRelationships,
      ...slideRelationships,
      ...extraPresentationRelationships,
    ]),
  };

  const defaultThemeCtx = createThemeContext(themeValue);
  for (const themePart of emittedThemeParts) {
    parts[themePart.partPath] = themePart.xml;
  }
  for (const overridePart of emittedThemeOverrideParts) {
    parts[overridePart.partPath] = overridePart.xml;
  }
  for (const allocatedMaster of allocatedMasters) {
    const masterThemeCtx =
      allocatedMaster.spec.themeContext ??
      (allocatedMaster.spec.theme === undefined
        ? defaultThemeCtx
        : createThemeContext(
            allocatedMaster.spec.theme,
            undefined,
            allocatedMaster.spec.colorMap === undefined
              ? {}
              : { colorMap: allocatedMaster.spec.colorMap },
          ));
    const masterLayoutIds = allocatedMaster.layouts.map((item) => ({
      id: item.layoutId,
      rId: item.masterRelId,
    }));
    parts[allocatedMaster.masterPart] =
      mastersEmitDriver !== undefined
        ? mastersEmitDriver.emitMaster(
            allocatedMaster.spec,
            masterLayoutIds,
            masterThemeCtx,
          )
        : masterXml(allocatedMaster.spec, masterLayoutIds, masterThemeCtx);
    parts[
      `ppt/slideMasters/_rels/slideMaster${allocatedMaster.masterNumber}.xml.rels`
    ] = relationships([
      ...allocatedMaster.layouts.map((item) => ({
        id: item.masterRelId,
        type: `${namespaces.r}/slideLayout`,
        target: `../slideLayouts/slideLayout${item.layoutNumber}.xml`,
      })),
      {
        id: `rId${allocatedMaster.layouts.length + 1}`,
        type: `${namespaces.r}/theme`,
        target: allocatedMaster.themeRelTarget,
      },
      ...(allocatedMaster.spec.extraRelationships ?? []),
    ]);
    for (const allocatedLayout of allocatedMaster.layouts) {
      const layoutThemeCtx =
        allocatedLayout.spec.themeOverride !== undefined ||
        allocatedLayout.spec.colorMapOverride !== undefined
          ? masterThemeCtx.withNativeOverrides(
              allocatedLayout.spec.themeOverride,
              allocatedLayout.spec.colorMapOverride,
            )
          : masterThemeCtx;
      parts[allocatedLayout.layoutPart] =
        mastersEmitDriver !== undefined
          ? mastersEmitDriver.emitLayout(allocatedLayout.spec, layoutThemeCtx)
          : layoutXml(allocatedLayout.spec, layoutThemeCtx);
      const layoutRels: PptxRelationship[] = [
        {
          id: "rId1",
          type: `${namespaces.r}/slideMaster`,
          target: `../slideMasters/slideMaster${allocatedMaster.masterNumber}.xml`,
        },
        ...(allocatedLayout.themeOverrideTarget === undefined
          ? []
          : [
              {
                id: "rId2",
                type: `${namespaces.r}/themeOverride`,
                target: allocatedLayout.themeOverrideTarget,
              },
            ]),
        ...(allocatedLayout.spec.extraRelationships ?? []),
      ];
      parts[
        `ppt/slideLayouts/_rels/slideLayout${allocatedLayout.layoutNumber}.xml.rels`
      ] = relationships(layoutRels);
    }
  }

  slides.forEach(
    (
      {
        shapeXml,
        slideXml,
        backgroundXml,
        hidden,
        showMasterPlaceholderAnimations,
        showMasterShapes,
        layoutKey,
        colorMapOverride,
      },
      index,
    ) => {
      const targetLayoutPart =
        (layoutKey === undefined
          ? undefined
          : layoutPartByKey.get(layoutKey)) ?? fallbackLayoutPart;
      const targetLayoutRel = `../${targetLayoutPart.slice("ppt/".length)}`;
      const colorMapOvrXml =
        mastersEmitDriver !== undefined
          ? mastersEmitDriver.emitColorMap(
              colorMapOverride === undefined ? {} : { colorMapOverride },
            )
          : colorMapOverrideXml(colorMapOverride);
      parts[`ppt/slides/slide${index + 1}.xml`] = slide(
        slides[index]!.id,
        shapeXml,
        slideXml ?? "",
        backgroundXml ?? "",
        hidden ?? false,
        showMasterPlaceholderAnimations,
        colorMapOverride,
        showMasterShapes,
        slides[index]!.name,
        colorMapOvrXml,
      );
      const slideOverrideTarget = slideThemeOverrideTargets[index];
      const slideRels: PptxRelationship[] = [
        {
          id: "rId1",
          type: `${namespaces.r}/slideLayout`,
          target: targetLayoutRel,
        },
        ...slides[index]!.relationships,
        ...(slideOverrideTarget === undefined
          ? []
          : [
              {
                id: `rId${slides[index]!.relationships.length + 2}`,
                type: `${namespaces.r}/themeOverride`,
                target: slideOverrideTarget,
              },
            ]),
      ];
      parts[`ppt/slides/_rels/slide${index + 1}.xml.rels`] =
        relationships(slideRels);
    },
  );
  if (title !== undefined) parts["docProps/core.xml"] = coreProperties(title);
  parts["docProps/app.xml"] = extendedProperties();
  for (const resource of resources) {
    parts[`ppt/media/${resource.name}`] = resource.bytes;
  }
  for (const part of packageParts) {
    parts[part.path] = part.content;
  }
  for (const relationshipSet of packageRelationships) {
    if (relationshipSet.sourcePath === "ppt/presentation.xml") continue;
    const marker = relationshipSet.sourcePath.lastIndexOf("/");
    const directory =
      marker === -1 ? "" : relationshipSet.sourcePath.slice(0, marker + 1);
    const name = relationshipSet.sourcePath.slice(marker + 1);
    parts[`${directory}_rels/${name}.rels`] = relationships(
      relationshipSet.relationships,
    );
  }
  return parts;
}

export {
  assertXml10Characters,
  colorMapAttributesXml,
  colorMapOverrideXml,
  hasThemeOverrideContent,
  layoutXml,
  masterXml,
  pxToEmu,
  themeOverrideXml,
  themeXml,
  xmlDocument,
  xmlEscape,
};
