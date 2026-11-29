export type TimingIds = {
  take(): number;
  /** Allocated only when a contributor needs to reference the main sequence. */
  readonly mainSequenceId: number;
};

export type TimingBranches = {
  readonly rootChildren?: readonly string[];
  /** Requests a main sequence even when there are no authored click steps. */
  readonly requiresMainSequence?: boolean;
  readonly mainSequenceSteps?: readonly string[];
  /** Standalone effects to run at slide entry, before the first user click. */
  readonly startupEffects?: readonly string[];
  readonly buildList?: readonly string[];
};

/** A capability supplies branches of the part's timing root and allocates every cTn ID from ids. */
export type TimingContribution = (ids: TimingIds) => TimingBranches;

export function createTimingIds(): TimingIds {
  let next = 1;
  let mainSequenceId: number | undefined;
  return {
    get mainSequenceId() {
      return (mainSequenceId ??= next++);
    },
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
  const steps: string[] = [];
  const startupEffects: string[] = [];
  let requiresMainSequence = false;
  contributions.forEach((contribute, index) => {
    try {
      const branches = contribute(ids);
      requiresMainSequence ||= branches.requiresMainSequence === true;
      children.push(...(branches.rootChildren ?? []));
      steps.push(...(branches.mainSequenceSteps ?? []));
      startupEffects.push(...(branches.startupEffects ?? []));
      builds.push(...(branches.buildList ?? []));
    } catch (error) {
      onError(index, error);
    }
  });
  if (requiresMainSequence || steps.length > 0 || startupEffects.length > 0) {
    const sequenceId = ids.mainSequenceId;
    if (startupEffects.length > 0) {
      // A main-sequence onBegin trigger starts media in both PowerPoint and WPS.
      const entryId = ids.take();
      const parallelId = ids.take();
      steps.unshift(
        `<p:par><p:cTn id="${entryId}" fill="hold"><p:stCondLst><p:cond delay="indefinite"/><p:cond evt="onBegin" delay="0"><p:tn val="${sequenceId}"/></p:cond></p:stCondLst><p:childTnLst><p:par><p:cTn id="${parallelId}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>${startupEffects.join("")}</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>`,
      );
    }
    const timeNode = `<p:cTn id="${sequenceId}" dur="indefinite" nodeType="mainSeq"`;
    const mainTimeNode =
      steps.length === 0
        ? `${timeNode}/>`
        : `${timeNode}><p:childTnLst>${steps.join("")}</p:childTnLst></p:cTn>`;
    const slideTarget = "<p:tgtEl><p:sldTgt/></p:tgtEl>";
    const sequence = `<p:seq concurrent="1" nextAc="seek">${mainTimeNode}<p:prevCondLst><p:cond evt="onPrev" delay="0">${slideTarget}</p:cond></p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0">${slideTarget}</p:cond></p:nextCondLst></p:seq>`;
    children.unshift(sequence);
  }
  if (children.length === 0) return "";
  const buildList =
    builds.length === 0 ? "" : `<p:bldLst>${builds.join("")}</p:bldLst>`;
  return `<p:timing><p:tnLst><p:par><p:cTn id="${rootId}" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>${children.join("")}</p:childTnLst></p:cTn></p:par></p:tnLst>${buildList}</p:timing>`;
}
