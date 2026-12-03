import { spawnSync, type SpawnSyncReturns } from "node:child_process";
import { mkdir, symlink } from "node:fs/promises";
import { createRequire } from "node:module";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";

import type { SlideLayoutSource, SlidePropsBase } from "@pptxdk/core/document";
import type {
  CommonNode,
  PreviewError,
  PreviewPlaceholder,
  Rect,
  ResolutionReport,
  ResolvedLayout,
  ResolvedObject,
  ScreenPoint,
  SlideLocator,
} from "@pptxdk/core/kernel";
import { paint, validatePaintOptions } from "@pptxdk/preview";
import type { Key, ReactElement, ReactNode } from "react";

import * as author from "../../src/react.ts";

export type ElementProps = { readonly children?: ReactNode };

export type SlideProps = SlidePropsBase & {
  readonly layout?: SlideLayoutSource | undefined;
  readonly placeholders?: Readonly<
    Record<
      string,
      | CommonNode
      | ReactElement
      | string
      | readonly (CommonNode | ReactElement | string)[]
      | undefined
    >
  >;
};

type PreviewNode = Omit<ResolvedObject, "corners"> & {
  readonly path: string;
  readonly bounds?: Rect;
  readonly corners?: readonly ScreenPoint[];
};

export type PreviewPageResult = {
  readonly id: string;
  readonly page: number;
  readonly svg?: string;
  readonly png?: Uint8Array;
  readonly nodes: readonly PreviewNode[];
  readonly layouts: readonly ResolvedLayout[];
  readonly errors: readonly PreviewError[];
  readonly placeholders: readonly PreviewPlaceholder[];
};

export type PreviewResult = {
  readonly report: ResolutionReport;
  readonly pages: readonly PreviewPageResult[];
  readonly slides: readonly SlideLocator[];
  slide(id: string): SlideLocator;
};

export type PreviewOptions = {
  readonly pages?: readonly number[] | undefined;
  readonly signal?: AbortSignal | undefined;
};

const sdkRoot = fileURLToPath(new URL("../../", import.meta.url));
const require = createRequire(import.meta.url);

export async function prepareConsumerNodeModules(
  nodeModulesDir: string,
  options: { readonly includeNodeTypes?: boolean } = {},
): Promise<void> {
  const prepare = async (name: string, targetPath: string) => {
    const target = join(nodeModulesDir, name);
    await mkdir(dirname(target), { recursive: true });
    await symlink(targetPath, target, "dir");
  };
  await prepare("@officedk/pptxdk", sdkRoot);
  const packages = [
    "react",
    "@types/react",
    ...(options.includeNodeTypes === false ? [] : ["@types/node"]),
  ];
  for (const name of packages) {
    await prepare(name, dirname(require.resolve(name + "/package.json")));
  }
}

export function runSdkNode(args: readonly string[]): SpawnSyncReturns<string> {
  return spawnSync(process.execPath, args, { cwd: sdkRoot, encoding: "utf8" });
}

export const {
  Box,
  Cell,
  Chart,
  Deck,
  Group,
  Image,
  Line,
  MotionScope,
  Notes,
  DateTime,
  P,
  Placeholder,
  Row,
  Section,
  Shape,
  SlideLayout,
  SlideMaster,
  SlideNumber,
  Span,
  Step,
  Sub,
  Sup,
  Table,
  Text,
  appendJSX,
  expandDocument,
  useMotionScope,
} = author;

// Acceptance fixtures deliberately supply invalid placeholder bindings in runtime rejection cases.
export const Slide = author.Slide as (
  props: SlideProps & ElementProps & { readonly key?: Key | null },
) => ReactNode;

export { paint, validatePaintOptions };
