import {
  createMotionScopeHandle,
  createMotionScopeNode,
  createMotionStepIdentity,
  createMotionStepNode,
  type MotionProps,
  type MotionScopeHandle,
  type MotionScopeAuthorProps,
  type MotionStepAuthorProps,
} from "@pptxdk/core/document";
import { hostNodeCreator } from "@pptxdk/core/kernel";
import { createElement, useState, type ReactNode } from "react";

export { Box, type BoxProps } from "#/author/box-elements.ts";
export type { MotionProps } from "@pptxdk/core/document";

export type MotionScopeProps = MotionScopeAuthorProps & {
  readonly children?: ReactNode;
};

export type StepProps = MotionStepAuthorProps & {
  readonly children?: ReactNode;
};

/**
 * Keeps one pure scope identity for the lifetime of this component instance.
 *
 * The React hook only stores the plain handle; scope parent chains, click steps, and inheritance are
 * derived by the build from the document structure, so moving content does not carry React state.
 */
export function useMotionScope(): MotionScopeHandle {
  const [handle] = useState(createMotionScopeHandle);
  return handle;
}

/** Groups canvas children to declare timing relationships without creating layout or native objects. */
export function MotionScope(props: MotionScopeProps): ReactNode {
  const { children, ...declaration } = props;
  return createElement(
    "motion-scope",
    { ...declaration, [hostNodeCreator]: createMotionScopeNode },
    children,
  );
}

/** Groups canvas objects into a click step. Directly inside Text or Shape it groups only P children. Steps with the same number share a click. */
export function Step(props: StepProps): ReactNode {
  const { children, ...declaration } = props;
  const [stepIdentity] = useState(createMotionStepIdentity);
  return createElement(
    "motion-step",
    { ...declaration, stepIdentity, [hostNodeCreator]: createMotionStepNode },
    children,
  );
}

/**
 * Passes local motion props to a native object host.
 *
 * Object capabilities emit only local declarations; inherited scope, step, default entrance, and
 * disabled ancestors are resolved by the formal build from the current document.
 */
export function motionElement(
  type: string,
  props: MotionProps & {
    readonly children?: ReactNode;
    readonly [hostNodeCreator]?: unknown;
  },
): ReactNode {
  return createElement(type, props, props.children);
}
