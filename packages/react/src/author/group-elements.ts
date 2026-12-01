import {
  createGroupNode,
  type GroupDeclarationProps,
} from "@pptxdk/core/document";
import { hostNodeCreator } from "@pptxdk/core/kernel";
import type { ReactNode } from "react";

import { motionElement } from "#/author/motion-elements.ts";

export type GroupProps = GroupDeclarationProps & {
  readonly children?: ReactNode;
};

/** Native group of canvas objects. Place media under Slide or Box and page annotations directly under Slide. */
export function Group(props: GroupProps): ReactNode {
  return motionElement("group", {
    ...props,
    [hostNodeCreator]: createGroupNode,
  });
}
