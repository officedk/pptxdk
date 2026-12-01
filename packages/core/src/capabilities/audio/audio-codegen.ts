import { defineMediaCodegen } from "#/capabilities/shared/media-codegen.ts";

import { detectAudio } from "./audio-source.ts";

export const audioCodegen = defineMediaCodegen("audio", detectAudio);
