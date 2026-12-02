import { posix as path } from "node:path";

import { defineRule } from "@boringparts/verule";

const capabilityPath =
  /^packages\/core\/(?:src|dist)\/capabilities\/([^/]+)\/(.+)$/u;
const familyPath = /^groups\/([^/]+)\//u;

export const capabilityEncapsulation = defineRule({
  id: "capability-encapsulation",
  description:
    "Keep capability implementations and chart families private to their owners.",
  async run(ctx) {
    const directory = path.dirname(ctx.project.configFile);
    const files = ctx.project.sourceFiles.filter((file) =>
      file.startsWith(
        directory === "packages/core"
          ? "packages/core/src/capabilities/"
          : directory + "/src/",
      ),
    );
    if (!files.length) return;
    for (const dep of await ctx.moduleDependencies({ files })) {
      const spec = dep.specifier;
      const target = dep.status === "resolved" ? dep.targetFile : undefined;
      const source = capabilityPath.exec(dep.file);
      const dest = target ? capabilityPath.exec(target) : null;
      // Package exports reject deep specifiers before the resolver can supply a target.
      const deepSpecifier =
        /^@pptxdk\/core\/(?:capabilities\/[^/]+\/|(?:src|dist)\/capabilities\/)/u.test(
          spec ?? "",
        );
      const sourceFamily =
        source?.[1] === "chart" && familyPath.exec(source[2]!)?.[1];
      const targetFamily =
        dest?.[1] === "chart" && familyPath.exec(dest[2]!)?.[1];
      const siblingFamily =
        sourceFamily && targetFamily && sourceFamily !== targetFamily;
      const sharedInfrastructure =
        dest?.[1] === "shared" &&
        (source || spec === "@pptxdk/core/system-fonts");
      const privateCapability =
        dest &&
        source?.[1] !== dest[1] &&
        !sharedInfrastructure &&
        !/^entry(?:\.d)?\.[cm]?ts$/u.test(dest[2]!);
      if (deepSpecifier || siblingFamily || privateCapability) {
        ctx.report({
          at: dep.location,
          message:
            "Import capabilities through their public entry and keep chart family implementations independent.",
          basis: [dep],
        });
      } else if (dep.status === "inconclusive") {
        ctx.recordGaps(dep.gaps);
      }
    }
  },
});
