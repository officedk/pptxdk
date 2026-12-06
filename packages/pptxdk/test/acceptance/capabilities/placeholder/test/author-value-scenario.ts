import assert from "node:assert/strict";

import {
  defineSlideLayout,
  defineTheme,
  type LayoutContentPlaceholderRole,
  type LayoutPlaceholderSpec,
  type MasterPlaceholderRole,
  type MasterPlaceholderSpec,
} from "@officedk/pptxdk";
import {
  placeholder,
  deck,
  slide,
  slideLayout,
  slideMaster,
} from "@officedk/pptxdk/vanilla";
import { createElement } from "react";

import {
  layoutPlaceholderRoles,
  masterPlaceholderRoles,
} from "../../../../helpers/author-vocabulary.ts";
import { presetGeometryTuple } from "../../../../helpers/preset-geometries.ts";
import type { CapabilityScenario } from "../../../acceptance-runner.ts";
import {
  Deck,
  Placeholder,
  Slide,
  SlideLayout,
  SlideMaster,
} from "../../../adapters.ts";
import {
  authorItalicFont,
  authorSchemeColors,
  authorStyleVariants,
  placeholderDeclarationStyleVariants,
  placeholderSlotStyleVariants,
} from "../../author-value-variants.ts";

const placeholderTheme = defineTheme({
  name: "Author Value Placeholders",
  fonts: {
    major: authorItalicFont,
    minor: authorItalicFont,
    majorEastAsian: authorItalicFont,
    minorEastAsian: authorItalicFont,
  },
});

const customGeometry = {
  type: "custom" as const,
  width: 100,
  height: 100,
  paths: [
    {
      commands: [
        { op: "M" as const, x: 0, y: 0 },
        { op: "L" as const, x: 100, y: 0 },
        {
          op: "C" as const,
          x1: 100,
          y1: 0,
          x2: 100,
          y2: 100,
          x: 50,
          y: 100,
        },
        { op: "Q" as const, x1: 25, y1: 100, x: 0, y: 50 },
        { op: "Z" as const },
      ],
    },
  ],
};

const listLevelStyleKeys = new Set([
  "align",
  "color",
  "eastAsianFontFamily",
  "fontFamily",
  "fontSize",
  "fontStyle",
  "fontWeight",
  "lang",
  "letterSpacing",
  "lineHeight",
  "spacingAfter",
  "textDecoration",
  "textShadow",
  "textStroke",
  "textTransform",
  "textWrap",
  "verticalAlign",
  "list",
  "marginLeft",
  "indent",
]);

const listLevelVariants = [
  ...authorStyleVariants
    .map((variant) =>
      Object.fromEntries(
        Object.entries(variant).filter(([key]) => listLevelStyleKeys.has(key)),
      ),
    )
    .filter((variant) => Object.keys(variant).length > 0),
  ...authorSchemeColors.map((color) => ({
    textStroke: { style: "solid" as const, color, width: 1 },
  })),
  { eastAsianFontFamily: authorItalicFont },
  { list: { type: "bullet" as const, character: "•" } },
  {
    list: {
      type: "number" as const,
      style: "arabicPeriod" as const,
      startAt: 1,
    },
  },
];

function buildPlaceholderSpecs<
  Role extends LayoutContentPlaceholderRole | MasterPlaceholderRole,
>(
  roles: readonly Role[],
  defaultRole: Role,
  listRole: Role,
): Readonly<Record<string, LayoutPlaceholderSpec<Role>>> {
  const specs: Record<string, LayoutPlaceholderSpec<Role>> = {};
  let idx = 0;
  const nextIndex = (): number => {
    idx += 1;
    return idx;
  };
  for (const [index, geometry] of presetGeometryTuple.entries()) {
    specs[`geometry-${index}`] = {
      type: roles[index % roles.length]!,
      idx: nextIndex(),
      geometry,
    };
  }
  specs["geometry-preset-object"] = {
    type: defaultRole,
    idx: nextIndex(),
    geometry: { type: "preset", name: "roundRect", adjust: { adj: 16667 } },
  };
  specs["geometry-custom"] = {
    type: defaultRole,
    idx: nextIndex(),
    geometry: customGeometry,
  };
  specs["orient-horz"] = {
    type: defaultRole,
    idx: nextIndex(),
    orient: "horz",
  };
  specs["orient-vert"] = {
    type: defaultRole,
    idx: nextIndex(),
    orient: "vert",
  };
  specs["size-quarter"] = {
    type: defaultRole,
    idx: nextIndex(),
    size: "quarter",
  };
  specs["size-half"] = { type: defaultRole, idx: nextIndex(), size: "half" };
  specs["size-full"] = { type: defaultRole, idx: nextIndex(), size: "full" };
  for (const [index, style] of placeholderSlotStyleVariants.entries()) {
    specs[`style-${index}`] = {
      type: defaultRole,
      idx: nextIndex(),
      style,
    };
  }
  specs["style-bottom-auto"] = {
    type: defaultRole,
    idx: nextIndex(),
    style: {
      position: "absolute",
      left: 10,
      top: 10,
      width: 20,
      height: 20,
      bottom: "auto",
    },
  };
  for (const [index, levelStyle] of listLevelVariants.entries()) {
    specs[`list-level-${index}`] = {
      type: listRole,
      idx: nextIndex(),
      listStyles: { 1: levelStyle },
    };
  }
  return specs;
}

const coveragePlaceholders: Readonly<Record<string, LayoutPlaceholderSpec>> =
  buildPlaceholderSpecs(layoutPlaceholderRoles, "obj", "body");
const masterCoveragePlaceholders: Readonly<
  Record<string, MasterPlaceholderSpec>
> = buildPlaceholderSpecs(masterPlaceholderRoles, "body", "body");

const coverageLayout = defineSlideLayout({
  id: "av-placeholder-coverage",
  name: "Author Value Placeholder Coverage",
  type: "obj",
  preserve: true,
  placeholders: coveragePlaceholders,
});

const boundLayout = defineSlideLayout({
  id: "av-placeholder-bindings",
  name: "Author Value Placeholder Bindings",
  type: "obj",
  preserve: true,
  placeholders: {
    ...Object.fromEntries(
      placeholderDeclarationStyleVariants.map((_, index) => [
        `slot-${index}`,
        {
          type: "obj",
          idx: index + 1,
          size: "full",
        } satisfies LayoutPlaceholderSpec,
      ]),
    ),
    "slot-link": {
      type: "obj",
      idx: placeholderDeclarationStyleVariants.length + 1,
      size: "full",
      style: {
        position: "absolute",
        left: 20,
        top: 20,
        width: 20,
        height: 20,
      },
    },
  },
});

const boundPlaceholders = placeholderDeclarationStyleVariants.map(
  (style, index) => {
    const hasPosition = "position" in style;
    const hasInset = "inset" in style;
    return {
      id: `av-placeholder-${index}`,
      placeholder: `slot-${index}`,
      style: {
        ...(hasPosition
          ? {}
          : hasInset
            ? { position: "relative" as const }
            : {
                position: "absolute" as const,
                left: (index % 10) * 12,
                top: Math.floor(index / 10) * 12,
              }),
        width: 20,
        height: 20,
        ...style,
      },
    };
  },
);

/**
 * Exercises placeholder author schema enumerations: every preset and custom geometry, placeholder
 * roles and sizes, the shared style vocabulary, list levels, and hyperlink actions.
 */
export const placeholderAuthorValueScenario: CapabilityScenario = {
  id: "placeholder-author-value-coverage",
  capability: "placeholder",
  description:
    "Dense master, layout, and bound placeholder coverage for geometry, role, size, style, list, and link values.",
  visualCheckpoints: [
    "The bound-placeholder slide renders unpopulated placeholder outlines without preview errors.",
  ],
  nativeCheckpoints: [
    "Every geometry and placeholder role is authored through the regular SlideMaster, SlideLayout, and Placeholder declaration path.",
  ],
  jsx() {
    return createElement(
      Deck,
      { width: 1280, height: 720, theme: placeholderTheme },
      createElement(
        SlideMaster,
        {
          id: "av-placeholder-master",
          name: "Author Value Placeholders",
          placeholders: masterCoveragePlaceholders,
        },
        createElement(SlideLayout, { layout: coverageLayout }),
        createElement(SlideLayout, { layout: boundLayout }),
      ),
      createElement(
        Slide,
        { id: "av-bound", layout: boundLayout },
        ...boundPlaceholders.map(({ id, placeholder, style }) =>
          createElement(Placeholder, { key: id, id, placeholder, style }),
        ),
        createElement(Placeholder, {
          id: "av-placeholder-link",
          placeholder: "slot-link",
          link: { action: "home" },
        }),
      ),
    );
  },
  document() {
    return deck({ width: 1280, height: 720, theme: placeholderTheme }).append(
      slideMaster({
        id: "av-placeholder-master",
        name: "Author Value Placeholders",
        placeholders: masterCoveragePlaceholders,
      }).append(slideLayout(coverageLayout), slideLayout(boundLayout)),
      slide({ id: "av-bound", layout: boundLayout }).append(
        ...boundPlaceholders.map(({ id, placeholder: role, style }) =>
          placeholder({ id, placeholder: role, style }),
        ),
        placeholder({
          id: "av-placeholder-link",
          placeholder: "slot-link",
          link: { action: "home" },
        }),
      ),
    );
  },
  assert({ validation, preview }) {
    assert.equal(validation.errors.length, 0);
    assert.equal(validation.slides.length, 1);
    const masterRoleSet = new Set(
      validation.masters?.[0]?.placeholders?.map(
        (placeholder) => placeholder.type,
      ) ?? [],
    );
    assert.deepEqual(
      [...masterRoleSet].sort(),
      [...masterPlaceholderRoles].sort(),
    );
    for (const page of preview.pages) {
      assert.deepEqual(page.errors, []);
    }
  },
};
