import { Box, Group, Slide, Table } from "@officedk/pptxdk/react";
import { box, group, slide, table } from "@officedk/pptxdk/vanilla";

const gaps = { gap: 8, rowGap: 4, columnGap: 2 };
box({
  style: { display: "flex", ...gaps, flexGrow: 1, fontWeight: 700 },
}).style({ gap: 12 });
group({ style: { display: "grid", ...gaps } });
slide({ id: "canvas", style: { display: "flex", ...gaps } });
table({ columns: [80], style: { display: "block", width: 80, flexGrow: 1 } });
// Container styles stay flat so spread composition compiles; gap tracks on a block or hidden
// container are rejected at build time as an invalid-style diagnostic instead.

void (
  <Box style={{ display: "grid", ...gaps, fontWeight: 700, flexGrow: 1 }} />
);
void (<Group style={{ display: "flex", ...gaps }} />);
void (<Slide id="canvas" style={{ display: "grid", ...gaps }} />);
void (<Table columns={[80]} style={{ width: 80, flexGrow: 1 }} />);
