import assert from "node:assert/strict";

import { documentCapabilities } from "@pptxdk/core";
import { imageCapability } from "@pptxdk/core/capabilities/image";
import { fade } from "@pptxdk/core/capabilities/motion";
import { deck, image, shape, slide, text } from "@pptxdk/core/document";
import { CommonNode } from "@pptxdk/core/kernel";
import { createResolver } from "@pptxdk/core/stages";
import { emit } from "@pptxdk/core/stages";
import {
  createImporter,
  A_NS,
  DIAGRAM_NS,
  MC_NS,
  OPC_REL_NS,
  P_NS,
  REL_HYPERLINK,
  REL_IMAGE,
  REL_OFFICE_DOCUMENT,
  REL_SLIDE,
  R_NS,
} from "@pptxdk/core/stages";
import { encodePng } from "@pptxdk/preview/png";
import { validatePptx } from "@pptxdk/validation";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { describe, it } from "vitest";

import { paint } from "../../../adapters.ts";

const importDocument = createImporter(documentCapabilities);
const resolveDocument = createResolver(documentCapabilities);

function createSamplePngBytes(): Uint8Array {
  const png = { width: 24, height: 12, data: new Uint8Array(24 * 12 * 4) };
  for (let y = 0; y < 12; y++) {
    for (let x = 0; x < 24; x++) {
      png.data.set(
        x < 12 ? [230, 40, 40, 255] : [30, 130, 230, 255],
        (y * 24 + x) * 4,
      );
    }
  }
  return encodePng(png);
}

const samplePng = createSamplePngBytes();

function firstSlideNode(document: CommonNode): CommonNode {
  const slideNode = document.children.find(
    (child): child is CommonNode =>
      child instanceof CommonNode && child.type === "slide",
  );
  assert.ok(slideNode !== undefined, "Expected an imported Slide node");
  return slideNode;
}

describe("Image roundtrip, external links, and partial loss recovery", () => {
  it("detaches embedded image bytes on import and keeps image, crop, and links editable after zeroing inputBytes", async () => {
    const doc = deck({ width: 640, height: 360 }).append(
      slide({ id: "page-1" }).append(
        image({
          id: "hero",
          name: "HeroPhoto",
          src: samplePng,
          crop: { left: 0.25 },
          link: { id: "page-2" },
          style: {
            position: "absolute",
            left: 30,
            top: 40,
            width: 160,
            height: 80,
            opacity: 0.8,
          },
        }),
      ),
      slide({ id: "page-2" }).append(
        image({
          id: "logo",
          name: "Logo",
          src: samplePng,
          style: {
            position: "absolute",
            left: 40,
            top: 40,
            width: 80,
            height: 40,
          },
          link: { url: "https://example.com/about" },
        }),
      ),
    );

    const emitted = await emit(await resolveDocument(doc));
    const inputCopy = new Uint8Array(emitted.pptx);
    const pendingImported = importDocument(inputCopy);
    // Prove zero retention of caller-owned ZIP bytes.
    inputCopy.fill(0);
    const imported = await pendingImported;

    assert.deepEqual(imported.report.diagnostics, []);
    const slide1 = firstSlideNode(imported.document);
    const importedHero = slide1.children[0] as CommonNode;
    assert.equal(importedHero.kind, "image");
    assert.deepEqual(
      { ...(importedHero.props["link"] as Record<string, unknown>) },
      { id: "page-2" },
    );
    assert.deepEqual(
      { ...(importedHero.props["crop"] as Record<string, unknown>) },
      { left: 0.25 },
    );

    // Edit crop & position on the imported image node, then re-emit and paint offline.
    importedHero.style({ left: 80 }).set({ crop: { right: 0.5 } });
    const reResolved = await resolveDocument(imported.document);
    const reEmitted = await emit(reResolved);
    const rePainted = await paint(reResolved);
    const validation = await validatePptx(reEmitted.pptx);

    assert.deepEqual(validation.errors, []);
    assert.deepEqual(rePainted.pages[0]?.errors, []);
    assert.ok(rePainted.pages[0]?.png instanceof Uint8Array);
    const reHero = validation.slides[0]?.objects[0];
    assert.equal(reHero?.boxEmu.x, 80 * 9525);
    assert.deepEqual(reHero?.crop, { right: 50000 });
    assert.deepEqual(reHero?.link, { slideId: "page-2" });
  });

  it("reports native media pictures without a media capability as unsupported", async () => {
    const original = await emit(
      await resolveDocument(
        deck({ width: 640, height: 360 }).append(
          slide({ id: "page-1" }).append(
            image({ src: samplePng, name: "Video poster" }),
          ),
        ),
      ),
    );
    const files = unzipSync(original.pptx);
    const slidePart = "ppt/slides/slide1.xml";
    files[slidePart] = strToU8(
      strFromU8(files[slidePart]!).replace(
        "<p:nvPr/></p:nvPicPr>",
        '<p:nvPr><a:videoFile r:link="rId99"/></p:nvPr></p:nvPicPr>',
      ),
    );
    const importWithoutMedia = createImporter([imageCapability]);
    const imported = await importWithoutMedia(zipSync(files));
    assert.equal(firstSlideNode(imported.document).children.length, 0);
    assert.ok(
      imported.report.diagnostics.some(
        (diagnostic) =>
          diagnostic.code === "unsupported-mechanism" &&
          diagnostic.location.objectName === "Video poster",
      ),
    );
  });

  it("recognizes slide-entry media playback while isolating media placed in a click step", async () => {
    const emitted = await emit(
      await resolveDocument(
        deck({ width: 640, height: 360 }).append(
          slide({ id: "media" }).append(
            image({ src: samplePng, name: "Video poster" }),
          ),
        ),
      ),
    );
    const files = unzipSync(emitted.pptx);
    const slidePart = "ppt/slides/slide1.xml";
    const relsPart = "ppt/slides/_rels/slide1.xml.rels";
    files[slidePart] = strToU8(
      strFromU8(files[slidePart]!)
        .replace(
          "<p:nvPr/></p:nvPicPr>",
          '<p:nvPr><a:videoFile r:link="rId98"/><p:extLst><p:ext uri="{DAA4B4D4-6D71-4841-9C94-3DE7FCFB9230}"><p14:media xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" r:embed="rId99"/></p:ext></p:extLst></p:nvPr></p:nvPicPr>',
        )
        .replace(
          "</p:sld>",
          '<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst><p:seq concurrent="1" nextAc="seek"><p:cTn id="3" dur="indefinite" nodeType="mainSeq"><p:childTnLst><p:par><p:cTn id="4" fill="hold"><p:stCondLst><p:cond delay="indefinite"/><p:cond evt="onBegin" delay="0"><p:tn val="3"/></p:cond></p:stCondLst><p:childTnLst><p:par><p:cTn id="5" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="6" presetID="1" presetClass="mediacall" nodeType="withEffect"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:cmd type="call" cmd="playFrom(0.0)"><p:cBhvr><p:cTn id="7" dur="1"/><p:tgtEl><p:spTgt spid="2"/></p:tgtEl></p:cBhvr></p:cmd></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:seq><p:video><p:cMediaNode><p:cTn id="2"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst></p:cTn><p:tgtEl><p:spTgt spid="2"/></p:tgtEl></p:cMediaNode></p:video></p:childTnLst></p:cTn></p:par></p:tnLst></p:timing></p:sld>',
        ),
    );
    files[relsPart] = strToU8(
      strFromU8(files[relsPart]!).replace(
        "</Relationships>",
        '<Relationship Id="rId98" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/video" Target="../media/control.mp4"/><Relationship Id="rId99" Type="http://schemas.microsoft.com/office/2007/relationships/media" Target="../media/control.mp4"/></Relationships>',
      ),
    );
    files["[Content_Types].xml"] = strToU8(
      strFromU8(files["[Content_Types].xml"]!).replace(
        "</Types>",
        '<Default Extension="mp4" ContentType="video/mp4"/></Types>',
      ),
    );
    files["ppt/media/control.mp4"] = Uint8Array.of(
      0,
      0,
      0,
      16,
      102,
      116,
      121,
      112,
      105,
      115,
      111,
      109,
      0,
      0,
      0,
      0,
    );
    const bytes = zipSync(files);

    const result = await validatePptx(bytes, { allowedExtensions: ["p14"] });
    assert.deepEqual(result.errors, []);
    assert.equal(result.slides[0]?.objects[0]?.kind, "video");
    assert.equal(result.slides[0]?.animations?.length ?? 0, 0);
    const imported = await importDocument(bytes);
    assert.ok(
      !imported.report.diagnostics.some(
        (entry) =>
          entry.code === "unsupported-mechanism" &&
          entry.mechanismHint === "media-in-main-sequence",
      ),
    );
    const clickTiming = strFromU8(files[slidePart]).replace(
      '<p:cond evt="onBegin" delay="0"><p:tn val="3"/></p:cond>',
      "",
    );
    const clickBytes = zipSync({ ...files, [slidePart]: strToU8(clickTiming) });
    const clicked = await importDocument(clickBytes);
    assert.ok(
      clicked.report.diagnostics.some(
        (entry) =>
          entry.code === "unsupported-mechanism" &&
          entry.mechanismHint === "media-in-main-sequence",
      ),
    );
    assert.ok(
      (await validatePptx(clickBytes)).errors.some(
        (entry) => entry.code === "unsupported-animation",
      ),
    );
    const disallowed = await validatePptx(bytes, { allowedExtensions: [] });
    assert.ok(
      disallowed.errors.some((issue) => issue.code === "forbidden-extension"),
    );
  });

  it("isolates graphic motion on a media picture and preserves the adjacent shape effect", async () => {
    const initial = await emit(
      await resolveDocument(
        deck({ width: 640, height: 360 }).append(
          slide({ id: "mixed-motion" }).append(
            image({ src: samplePng, name: "Media poster", enter: fade() }),
            shape({
              name: "Shape",
              enter: fade(),
              style: { width: 30, height: 30 },
            }),
          ),
        ),
      ),
    );
    const files = unzipSync(initial.pptx);
    const slidePart = "ppt/slides/slide1.xml";
    files[slidePart] = strToU8(
      strFromU8(files[slidePart]!).replace(
        "<p:nvPr/></p:nvPicPr>",
        '<p:nvPr><a:audioFile r:link="rId99"/></p:nvPr></p:nvPicPr>',
      ),
    );
    const imported = await importDocument(zipSync(files));
    assert.ok(
      imported.report.diagnostics.some(
        (diagnostic) =>
          diagnostic.code === "unsupported-mechanism" &&
          diagnostic.mechanismHint === "graphic-motion-on-media" &&
          diagnostic.location.objectId === 2,
      ),
    );
    const rebuilt = await emit(await resolveDocument(imported.document));
    const validated = await validatePptx(rebuilt.pptx);
    assert.deepEqual(validated.errors, []);
    const recovered = validated.slides[0]!;
    const effects = recovered.animations?.flatMap((step) => step.effects);
    assert.deepEqual(
      effects?.map((effect) => effect.targetId),
      [recovered.objects.find((object) => object.name === "Shape")?.id],
    );
  });

  it("preserves external linked images (r:link) and external web links with zero network access during import and re-emit", async () => {
    const originalFetch = globalThis.fetch;
    let networkCalls = 0;
    globalThis.fetch = () => {
      networkCalls += 1;
      throw new Error("Network access is forbidden during offline import");
    };

    try {
      const doc = deck({ width: 640, height: 360 }).append(
        slide({ id: "ext-slide" }).append(
          image({
            id: "ext-img",
            name: "ExternalBanner",
            src: { externalUrl: "https://cdn.example.com/banner.png" },
            style: {
              position: "absolute",
              left: 40,
              top: 50,
              width: 240,
              height: 120,
            },
            link: { url: "https://example.com/landing" },
          }),
          image({
            id: "local-img",
            name: "LocalSibling",
            src: samplePng,
            style: {
              position: "absolute",
              left: 320,
              top: 50,
              width: 120,
              height: 60,
            },
          }),
        ),
      );

      const initialEmit = await emit(await resolveDocument(doc));
      const initialValidation = await validatePptx(initialEmit.pptx);
      assert.deepEqual(initialValidation.errors, []);
      assert.equal(
        initialValidation.slides[0]?.objects[0]?.image?.externalTarget,
        "https://cdn.example.com/banner.png",
      );

      const imported = await importDocument(new Uint8Array(initialEmit.pptx));
      assert.equal(networkCalls, 0);
      assert.deepEqual(imported.report.diagnostics, []);

      const slideNode = firstSlideNode(imported.document);
      const importedExt = slideNode.children[0] as CommonNode;
      assert.deepEqual(
        { ...(importedExt.props["src"] as Record<string, unknown>) },
        { externalUrl: "https://cdn.example.com/banner.png" },
      );
      assert.deepEqual(
        { ...(importedExt.props["link"] as Record<string, unknown>) },
        { url: "https://example.com/landing" },
      );

      const reResolved = await resolveDocument(imported.document);
      const reEmitted = await emit(reResolved);
      const rePainted = await paint(reResolved);
      const reValidation = await validatePptx(reEmitted.pptx);

      assert.equal(networkCalls, 0);
      assert.deepEqual(reValidation.errors, []);
      assert.equal(
        reValidation.slides[0]?.objects[0]?.image?.externalTarget,
        "https://cdn.example.com/banner.png",
      );
      assert.deepEqual(reValidation.slides[0]?.objects[0]?.link, {
        url: "https://example.com/landing",
      });

      // Offline paint records a structured placeholder for the external image while still rendering sibling content to PNG.
      assert.deepEqual(rePainted.pages[0]?.errors, []);
      assert.equal(rePainted.pages[0]?.placeholders.length, 1);
      assert.equal(
        rePainted.pages[0]?.placeholders[0]?.url,
        "https://cdn.example.com/banner.png",
      );
      assert.deepEqual(reResolved.slides[0]?.children()[0]?.image, {
        kind: "external",
        ...(importedExt.id === undefined ? {} : { id: importedExt.id }),
        path: rePainted.pages[0].placeholders[0].path,
        url: "https://cdn.example.com/banner.png",
        placeholder: rePainted.pages[0].placeholders[0],
      });
      assert.ok(rePainted.pages[0]?.png instanceof Uint8Array);

      const zip = unzipSync(reEmitted.pptx);
      const slide1Xml = strFromU8(zip["ppt/slides/slide1.xml"]!);
      assert.match(slide1Xml, /<a:blip r:link="rId/u);
    } finally {
      globalThis.fetch = originalFetch;
    }
  });

  it("isolates missing media parts, corrupt image bytes, and broken .rels references while preserving adjacent editable content", async () => {
    const validSibling = text("Healthy Sibling", {
      id: "healthy-text",
      name: "HealthySibling",
      style: {
        position: "absolute",
        left: 40,
        top: 220,
        width: 240,
        height: 40,
        fontSize: "16pt",
        color: "#0F172A",
      },
    });
    const base = await emit(
      await resolveDocument(
        deck({ width: 640, height: 360 }).append(
          slide({ id: "recovery-slide" }).append(
            image({
              id: "missing-media",
              name: "MissingPic",
              src: samplePng,
              style: {
                position: "absolute",
                left: 40,
                top: 30,
                width: 100,
                height: 50,
              },
              link: { url: "https://example.com/broken-pic-link" },
            }),
            validSibling,
          ),
        ),
      ),
    );

    const zipEntries = unzipSync(base.pptx);
    // 1. Delete the media part while keeping slide1.xml and slide1.xml.rels referencing it.
    const mediaKey = Object.keys(zipEntries).find((k) =>
      k.startsWith("ppt/media/"),
    )!;
    delete zipEntries[mediaKey];
    const missingMediaResult = await importDocument(zipSync(zipEntries));
    const missingDiag = missingMediaResult.report.diagnostics.find(
      (d) => d.code === "missing-target-part",
    );
    assert.ok(missingDiag !== undefined);
    assert.equal(missingDiag.category, "corrupt-input");
    assert.equal(missingDiag.disposition, "omitted");
    assert.equal(missingDiag.location.part, "ppt/slides/slide1.xml");
    assert.equal(missingDiag.location.slideIndex, 0);
    assert.equal(missingDiag.location.objectName, "MissingPic");
    assert.equal(missingDiag.targetPart, mediaKey);
    assert.ok(
      missingDiag.cascaded?.some((c) => c.role === "link"),
      "Expected cascaded link omission on omitted picture",
    );

    // Adjacent valid text object survives and remains editable & re-emittable!
    const recoveredSlide = firstSlideNode(missingMediaResult.document);
    assert.equal(recoveredSlide.children.length, 1);
    const siblingNode = recoveredSlide.children[0] as CommonNode;
    assert.equal(siblingNode.kind, "text");
    assert.equal(siblingNode.props["name"], "HealthySibling");
    (
      siblingNode as unknown as {
        style(patch: Readonly<Record<string, unknown>>): unknown;
      }
    ).style({ left: 60 });
    const reEmitted = await emit(
      await resolveDocument(missingMediaResult.document),
    );
    const reValidated = await validatePptx(reEmitted.pptx);
    assert.deepEqual(reValidated.errors, []);

    // 2. Replace media bytes with corrupt non-image bytes -> corrupt-part diagnostic + sibling preserved.
    zipEntries[mediaKey] = new Uint8Array([0x00, 0x11, 0x22, 0x33]);
    const corruptBytesResult = await importDocument(zipSync(zipEntries));
    const corruptDiag = corruptBytesResult.report.diagnostics.find(
      (d) => d.code === "corrupt-part",
    );
    assert.ok(corruptDiag !== undefined);
    assert.equal(corruptDiag.category, "corrupt-input");
    assert.equal(corruptDiag.disposition, "omitted");
    assert.equal(corruptDiag.location.objectName, "MissingPic");
    assert.ok(
      corruptDiag.cascaded?.some(
        (c) => c.role === "media" && c.location.part === mediaKey,
      ),
    );
    assert.equal(
      firstSlideNode(corruptBytesResult.document).children.length,
      1,
    );

    // 3. Corrupt a link relationship on a healthy image -> broken-relationship omits ONLY the link and keeps the image!
    const healthyBase = unzipSync(
      (
        await emit(
          await resolveDocument(
            deck({ width: 640, height: 360 }).append(
              slide({ id: "broken-link-slide" }).append(
                image({
                  id: "healthy-img",
                  name: "HealthyImage",
                  src: samplePng,
                  style: {
                    position: "absolute",
                    left: 40,
                    top: 40,
                    width: 120,
                    height: 60,
                  },
                  link: { url: "https://example.com/ok" },
                }),
              ),
            ),
          ),
        )
      ).pptx,
    );
    const relsXml = strFromU8(
      healthyBase["ppt/slides/_rels/slide1.xml.rels"]!,
    ).replace(/Target="https:\/\/example\.com\/ok"/u, 'Target=""');
    healthyBase["ppt/slides/_rels/slide1.xml.rels"] = strToU8(relsXml);
    const brokenRelResult = await importDocument(zipSync(healthyBase));
    const brokenRelDiag = brokenRelResult.report.diagnostics.find(
      (d) => d.code === "broken-relationship",
    );
    assert.ok(brokenRelDiag !== undefined);
    assert.equal(brokenRelDiag.disposition, "omitted");
    const keptImage = firstSlideNode(brokenRelResult.document)
      .children[0] as CommonNode;
    assert.equal(keptImage.kind, "image");
    assert.equal(keptImage.props["link"], undefined);
  });

  it("imports positioned mc:Fallback <p:pic> from mc:AlternateContent with compatibility-fallback loss diagnostics", async () => {
    const pptx = zipSync({
      "_rels/.rels":
        strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="${OPC_REL_NS}">
  <Relationship Id="rId1" Type="${REL_OFFICE_DOCUMENT}" Target="ppt/presentation.xml"/>
</Relationships>`),
      "ppt/presentation.xml":
        strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="${A_NS}" xmlns:r="${R_NS}" xmlns:p="${P_NS}">
  <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
  <p:sldIdLst><p:sldId id="256" r:id="rId2"/></p:sldIdLst>
  <p:sldSz cx="6096000" cy="3429000"/>
  <p:notesSz cx="6858000" cy="9144000"/>
</p:presentation>`),
      "ppt/_rels/presentation.xml.rels":
        strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="${OPC_REL_NS}">
  <Relationship Id="rId2" Type="${REL_SLIDE}" Target="slides/slide1.xml"/>
</Relationships>`),
      "ppt/slides/_rels/slide1.xml.rels":
        strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="${OPC_REL_NS}">
  <Relationship Id="rId1" Type="${REL_IMAGE}" Target="../media/fallback.png"/>
  <Relationship Id="rId2" Type="${REL_HYPERLINK}" Target="https://example.com/fallback" TargetMode="External"/>
</Relationships>`),
      "ppt/media/fallback.png": samplePng,
      "ppt/slides/slide1.xml":
        strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="${A_NS}" xmlns:r="${R_NS}" xmlns:p="${P_NS}" xmlns:mc="${MC_NS}" xmlns:dgm="${DIAGRAM_NS}" mc:Ignorable="dgm">
  <p:cSld name="mc-slide">
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      <mc:AlternateContent>
        <mc:Choice Requires="dgm">
          <p:graphicFrame>
            <p:nvGraphicFramePr><p:cNvPr id="2" name="Diagram"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
            <p:xfrm><a:off x="476250" y="476250"/><a:ext cx="1905000" cy="952500"/></p:xfrm>
            <a:graphic><a:graphicData uri="${DIAGRAM_NS}"/></a:graphic>
          </p:graphicFrame>
        </mc:Choice>
        <mc:Fallback>
          <p:pic>
            <p:nvPicPr>
              <p:cNvPr id="3" name="DiagramFallbackPic"><a:hlinkClick r:id="rId2"/></p:cNvPr>
              <p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr>
              <p:nvPr/>
            </p:nvPicPr>
            <p:blipFill>
              <a:blip r:embed="rId1"/>
              <a:stretch><a:fillRect/></a:stretch>
            </p:blipFill>
            <p:spPr>
              <a:xfrm><a:off x="476250" y="476250"/><a:ext cx="1905000" cy="952500"/></a:xfrm>
              <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
            </p:spPr>
          </p:pic>
        </mc:Fallback>
      </mc:AlternateContent>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sld>`),
    });

    const imported = await importDocument(pptx);
    const slideNode = imported.document.children[0] as CommonNode;
    assert.equal(slideNode.children.length, 1);
    const fallbackPic = slideNode.children[0] as CommonNode;
    assert.equal(fallbackPic.kind, "image");
    assert.equal(fallbackPic.props["name"], "DiagramFallbackPic");
    assert.deepEqual(
      { ...(fallbackPic.props["style"] as Record<string, unknown>) },
      {
        position: "absolute",
        left: 50,
        top: 50,
        width: 200,
        height: 100,
      },
    );
    assert.deepEqual(
      { ...(fallbackPic.props["link"] as Record<string, unknown>) },
      { url: "https://example.com/fallback" },
    );

    const fallbackDiag = imported.report.diagnostics.find(
      (d) => d.code === "compatibility-fallback",
    );
    assert.ok(fallbackDiag !== undefined);
    assert.equal(fallbackDiag.category, "unsupported");
    assert.equal(fallbackDiag.disposition, "fallback");
    assert.equal(fallbackDiag.selectedFallback, "image");
    assert.deepEqual(fallbackDiag.loss, {
      lost: "native-mechanism",
      retainedAs: "image",
    });

    // Re-resolve, re-emit, paint, and validate the recovered fallback image!
    const resolved = await resolveDocument(imported.document);
    const reEmitted = await emit(resolved);
    const painted = await paint(resolved);
    const validation = await validatePptx(reEmitted.pptx);
    assert.deepEqual(validation.errors, []);
    assert.deepEqual(painted.pages[0]?.errors, []);
    assert.ok(painted.pages[0]?.png instanceof Uint8Array);
  });
});
