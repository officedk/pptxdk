import {
  contentPlaceholderRoles,
  type ContentPlaceholderRole,
} from "#/kernel/index.ts";

export type PlaceholderObjectKind =
  | "text"
  | "image"
  | "video"
  | "table"
  | "chart";
type PlaceholderFillKind =
  | PlaceholderObjectKind
  | "slide-number"
  | "placeholder";

const genericContent = ["text", "image", "video", "table", "chart"] as const;

const placeholderFillsByRole = {
  title: ["text"],
  ctrTitle: ["text"],
  subTitle: ["text"],
  body: ["text"],
  dt: ["text"],
  ftr: ["text"],
  hdr: ["text"],
  sldNum: ["slide-number"],
  pic: ["image"],
  clipArt: ["image"],
  tbl: ["table"],
  chart: ["chart"],
  content: genericContent,
  obj: genericContent,
  dgm: ["placeholder"],
  media: ["placeholder", "video"],
} as const satisfies Readonly<
  Record<ContentPlaceholderRole, readonly PlaceholderFillKind[]>
>;

export type PlaceholderFillKindForRole<Role extends ContentPlaceholderRole> =
  (typeof placeholderFillsByRole)[Role][number];

function rolesForObject(
  kind: PlaceholderObjectKind,
): ReadonlySet<ContentPlaceholderRole> {
  return new Set(
    contentPlaceholderRoles.filter((role) => {
      const fills: readonly PlaceholderFillKind[] =
        placeholderFillsByRole[role];
      // SlideNumber is wrapped in a Text object when it fills a slot.
      return (
        fills.includes(kind) ||
        (kind === "text" && fills.includes("slide-number"))
      );
    }),
  );
}

export const compatiblePlaceholderRoles: Readonly<
  Record<PlaceholderObjectKind, ReadonlySet<ContentPlaceholderRole>>
> = {
  text: rolesForObject("text"),
  image: rolesForObject("image"),
  video: rolesForObject("video"),
  table: rolesForObject("table"),
  chart: rolesForObject("chart"),
};
