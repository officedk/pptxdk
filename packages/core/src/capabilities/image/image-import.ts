import { readPicture } from "#/capabilities/shared/picture-import.ts";
import { isPlaceholderPicElement } from "#/capabilities/shared/placeholder-import.ts";
import type {
  ShapeTreeImportContext,
  ShapeTreeImportHandler,
} from "#/kernel/pptx-read/index.ts";
import { mediaPictureKind } from "#/kernel/pptx-read/media.ts";

import { createImageNode } from "./image-declaration.ts";

function readImagePic(context: ShapeTreeImportContext) {
  return readPicture(context, {
    objectKind: "image",
    createNode: createImageNode,
  });
}

export const imageImportHandler: ShapeTreeImportHandler = {
  target: "shape-tree",
  localName: "pic",
  groupMember: true,
  matches: (cursor) =>
    mediaPictureKind(cursor.element) === undefined &&
    !isPlaceholderPicElement(cursor),
  read: readImagePic,
};

export const picturePlaceholderImportHandler: ShapeTreeImportHandler = {
  target: "shape-tree",
  localName: "pic",
  groupMember: true,
  matches: (cursor) =>
    mediaPictureKind(cursor.element) === undefined &&
    isPlaceholderPicElement(cursor),
  read: readImagePic,
};
