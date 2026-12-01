import { Box, Group, Slide, Table } from "@officedk/pptxdk/react";
import { box, group, slide, table } from "@officedk/pptxdk/vanilla";

const gaps = { gap: 8, rowGap: 4, columnGap: 2 };
box({
  style: { display: "flex", ...gaps, flexGrow: 1, fontWeight: 700 },
}).style({ gap: 12 });
group({ style: { display: "grid", ...gaps } });
slide({ id: "canvas", style: { display: "flex", ...gaps } });
table({ columns: [80], style: { display: "block", width: 80, flexGrow: 1 } });
// @ts-expect-error Omitting display selects block layout, including for shared style objects.
box({ style: gaps });
// @ts-expect-error Block boxes cannot set a row gap.
box({ style: { display: "block", rowGap: 8 } });
// @ts-expect-error Block groups cannot set a column gap.
group({ style: { columnGap: 8 } });
// @ts-expect-error Block slides cannot set a gap.
slide({ id: "canvas", style: { display: "block", gap: 8 } });

void (
  <Box style={{ display: "grid", ...gaps, fontWeight: 700, flexGrow: 1 }} />
);
void (<Group style={{ display: "flex", ...gaps }} />);
void (<Slide id="canvas" style={{ display: "grid", ...gaps }} />);
void (<Table columns={[80]} style={{ width: 80, flexGrow: 1 }} />);
// @ts-expect-error A block box cannot set a column gap.
void (<Box style={{ display: "block", columnGap: 8 }} />);
// @ts-expect-error An implicitly block box cannot set a gap.
void (<Box style={{ gap: 8 }} />);
// @ts-expect-error Block groups cannot set a row gap.
void (<Group style={{ display: "block", rowGap: 8 }} />);
// @ts-expect-error Block slides cannot set a gap.
void (<Slide id="canvas" style={{ gap: 8 }} />);
