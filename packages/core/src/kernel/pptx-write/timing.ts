export type TimingIds = {
  take(): number;
};

export type TimingBranches = {
  readonly rootChildren: readonly string[];
  readonly buildList?: readonly string[];
};

/** A capability supplies branches of the part's timing root and allocates every cTn ID from ids. */
export type TimingContribution = (ids: TimingIds) => TimingBranches;

export function createTimingIds(): TimingIds {
  let next = 1;
  return {
    take() {
      return next++;
    },
  };
}

export function writeTiming(
  contributions: readonly TimingContribution[],
  onError: (index: number, error: unknown) => void,
): string {
  if (contributions.length === 0) return "";
  const ids = createTimingIds();
  const rootId = ids.take();
  const children: string[] = [];
  const builds: string[] = [];
  contributions.forEach((contribute, index) => {
    try {
      const branches = contribute(ids);
      children.push(...branches.rootChildren);
      builds.push(...(branches.buildList ?? []));
    } catch (error) {
      onError(index, error);
    }
  });
  if (children.length === 0) return "";
  const buildList =
    builds.length === 0 ? "" : `<p:bldLst>${builds.join("")}</p:bldLst>`;
  return `<p:timing><p:tnLst><p:par><p:cTn id="${rootId}" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>${children.join("")}</p:childTnLst></p:cTn></p:par></p:tnLst>${buildList}</p:timing>`;
}
