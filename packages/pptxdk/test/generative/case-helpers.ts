/** Shared helpers for the generation-layer oracle, perturbation probes and counterexample tests. */
import type { CommonNode } from "@officedk/pptxdk";
import {
  deck,
  slideMaster,
  type DeckAuthorProps,
} from "@officedk/pptxdk/vanilla";

export type ComposableCase = {
  readonly deckProps: DeckAuthorProps;
  readonly masters: readonly CommonNode[];
  readonly sharedMasterLayouts?: readonly CommonNode[];
  readonly slides: readonly CommonNode[];
  readonly sections: readonly CommonNode[];
};

/** Composes one authored case fragment into a deck without reusing node instances. */
export function composeCaseFragment(fragment: ComposableCase): CommonNode {
  const document = deck(fragment.deckProps);
  if (fragment.sections.length > 0) document.append(...fragment.sections);
  if (fragment.masters.length > 0) document.append(...fragment.masters);
  if (
    fragment.sharedMasterLayouts !== undefined &&
    fragment.sharedMasterLayouts.length > 0
  ) {
    document.append(
      slideMaster({
        id: "fragment-shared-master",
        name: "Fragment Shared Master",
        preserve: true,
      }).append(...fragment.sharedMasterLayouts),
    );
  }
  if (fragment.slides.length > 0) document.append(...fragment.slides);
  return document;
}

export function describeError(error: unknown): string {
  if (error instanceof Error) return `${error.name}: ${error.message}`;
  return String(error);
}

export function sameBytes(left: Uint8Array, right: Uint8Array): boolean {
  if (left.length !== right.length) return false;
  for (let index = 0; index < left.length; index += 1) {
    if (left[index] !== right[index]) return false;
  }
  return true;
}
