import { defineMediaCodegen } from "#/capabilities/shared/media-codegen.ts";

import { detectVideo } from "./video-source.ts";

export const videoCodegen = defineMediaCodegen("video", detectVideo);
