import assert from "node:assert/strict";

import { validatePptx } from "@pptxdk/validation";
import { unzipSync, strFromU8, strToU8, zipSync } from "fflate";
import { it } from "vitest";

import { fillColor, repeat, fade } from "#/document/index.ts";
import { BuildError } from "#/kernel/index.ts";

import {
  Shape,
  Step,
  Text,
  MotionScope,
  useMotionScope,
} from "../../../../test/adapters.ts";
import { Deck, Slide } from "../../../../test/adapters.ts";
import { build } from "../../../../test/test-helpers.ts";

it("changes color by click step with fill color emphasis and maintains end state, allowing transitions from light to dark", async () => {
  const result = await build(
    <Deck width={320} height={180}>
      <Slide id="color">
        <Step n={1}>
          <Shape
            emphasis={fillColor({
              from: "#eeeeee",
              to: "#16324f",
              duration: 600,
            })}
            style={{
              position: "absolute",
              left: 20,
              top: 20,
              width: 80,
              height: 40,
              background: "#EEEEEE",
            }}
          />
        </Step>
      </Slide>
    </Deck>,
  );
  const file = await validatePptx(result.pptx);
  assert.deepEqual(file.errors, []);
  const steps = file.slides[0]?.animations;
  assert.equal(steps?.[0]?.trigger, "click");
  const effect = steps?.[0]?.effects[0];
  assert.deepEqual(
    [effect?.preset, effect?.durationMs, effect?.fromColor, effect?.toColor],
    ["fillColor", 600, "#EEEEEE", "#16324F"],
  );
  const xml = strFromU8(unzipSync(result.pptx)["ppt/slides/slide1.xml"]!);
  assert.match(xml, /<p:animClr/);
  assert.match(xml, /dur="600" fill="hold"/);
  assert.doesNotMatch(xml, /autoRev=/);
  assert.match(xml, /<p:from><a:srgbClr val="EEEEEE"/);
  assert.match(xml, /<p:to><a:srgbClr val="16324F"/);
});

it("rejects invalid colors, duplicates, and targets without solid fill", async () => {
  for (const [content, code] of [
    [
      <Shape
        emphasis={fillColor({ from: "red", to: "#16324F" })}
        style={{
          position: "absolute",
          left: 0,
          top: 0,
          width: 40,
          height: 40,
          background: "#FFFFFF",
        }}
      />,
      "invalid-prop",
    ],
    [
      <Shape
        emphasis={repeat(fillColor({ from: "#FFFFFF", to: "#16324F" }), 2)}
        style={{
          position: "absolute",
          left: 0,
          top: 0,
          width: 40,
          height: 40,
          background: "#FFFFFF",
        }}
      />,
      "invalid-prop",
    ],
    [
      <Shape
        emphasis={fillColor({ from: "#FFFFFF", to: "#16324F" })}
        style={{ position: "absolute", left: 0, top: 0, width: 40, height: 40 }}
      />,
      "invalid-prop",
    ],
    [
      <Text
        emphasis={fillColor({ from: "#FFFFFF", to: "#16324F" })}
        style={{
          position: "absolute",
          left: 0,
          top: 0,
          width: 120,
          height: 40,
        }}
      >
        文字
      </Text>,
      "invalid-prop",
    ],
  ] as const) {
    await assert.rejects(
      build(
        <Deck width={320} height={180}>
          <Slide id="invalid">{content}</Slide>
        </Deck>,
      ),
      (error: unknown) => {
        assert.ok(error instanceof BuildError);
        assert.equal(error.diagnostics[0]?.code, code);
        return true;
      },
    );
  }
});

it("chains subsequent content from completion cues of multiple color-changing components, remaining independent after reordering", async () => {
  function Region({ name, n }: { name: string; n: number }) {
    const region = useMotionScope();
    const caption = useMotionScope();
    return (
      <Step n={n}>
        <MotionScope scope={region}>
          <Shape
            id={name}
            name={name}
            emphasis={fillColor({
              from: "#FFFFFF",
              to: "#138A83",
              duration: 400,
            })}
            style={{
              position: "absolute",
              left: 20,
              top: n * 40,
              width: 50,
              height: 30,
              background: "#FFFFFF",
            }}
          />
        </MotionScope>
        <MotionScope scope={caption} startAt={region.end}>
          <Shape
            id={`${name}-caption`}
            name={`${name}-caption`}
            enter={fade({ duration: 200 })}
            style={{
              position: "absolute",
              left: 80,
              top: n * 40,
              width: 100,
              height: 30,
              background: "#16324F",
            }}
          />
        </MotionScope>
      </Step>
    );
  }
  for (const names of [
    ["east", "west"],
    ["west", "east"],
  ]) {
    const result = await build(
      <Deck width={320} height={180}>
        <Slide id="regions">
          {names.map((name, index) => (
            <Region key={name} name={name} n={index + 1} />
          ))}
        </Slide>
      </Deck>,
    );
    const file = await validatePptx(result.pptx);
    assert.deepEqual(file.errors, []);
    const steps = file.slides[0]?.animations;
    assert.equal(steps?.length, 2);
    for (const [index, step] of (steps ?? []).entries()) {
      assert.equal(step.trigger, "click");
      assert.deepEqual(
        step.effects.map(({ preset, durationMs, delayMs }) => [
          preset,
          durationMs,
          delayMs,
        ]),
        [
          ["fillColor", 400, 0],
          ["fade", 200, 400],
        ],
      );
      const target = file.slides[0]?.objects.find(
        ({ id }) => id === step.effects[0]?.targetId,
      );
      assert.equal(target?.name, names[index]);
    }
  }
});

it("rejects loss of end state hold, inverted, or duplicated color animations during standalone validation", async () => {
  const result = await build(
    <Deck width={320} height={180}>
      <Slide id="hold">
        <Shape
          emphasis={fillColor({ from: "#FFFFFF", to: "#138A83" })}
          style={{
            position: "absolute",
            left: 0,
            top: 0,
            width: 40,
            height: 40,
            background: "#FFFFFF",
          }}
        />
      </Slide>
    </Deck>,
  );
  const parts = unzipSync(result.pptx);
  const original = strFromU8(parts["ppt/slides/slide1.xml"]!);
  for (const changed of [
    original.replaceAll('fill="hold"', 'fill="remove"'),
    original.replace('presetID="9"', 'presetID="9" autoRev="1"'),
    original.replace('presetID="9"', 'presetID="9" repeatCount="2000"'),
  ]) {
    parts["ppt/slides/slide1.xml"] = strToU8(changed);
    const file = await validatePptx(zipSync(parts));
    assert.ok(
      file.errors.some(({ code }) => code === "invalid-fill-color-animation"),
    );
  }
});
