import { parse as parseXml } from "@office-open/xml";
import { describe, expect, it } from "vite-plus/test";

import { parseDrawingRun } from "./drawing-parse";

const xml =
  `<w:drawing xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ` +
  `xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ` +
  `xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ` +
  `xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup">` +
  `<wp:inline distT="0" distB="0" distL="0" distR="0">` +
  `<wp:extent cx="952500" cy="476250"/><wp:docPr id="1" name="Group"/>` +
  `<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup">` +
  `<wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr>` +
  `<a:xfrm rot="5400000" flipH="1" flipV="1">` +
  `<a:off x="0" y="0"/><a:ext cx="952500" cy="476250"/>` +
  `<a:chOff x="0" y="0"/><a:chExt cx="952500" cy="476250"/>` +
  `</a:xfrm></wpg:grpSpPr></wpg:wgp>` +
  `</a:graphicData></a:graphic></wp:inline></w:drawing>`;

const ctx = {
  resolveRelationship: () => undefined,
  getPart: () => undefined,
  getRaw: () => undefined,
  docx: {
    partRefs: {
      media: new Map(),
      charts: new Map(),
      diagramData: new Map(),
      hyperlinks: new Map(),
    },
    doc: { get: () => undefined, getRaw: () => undefined },
  },
} as any;

describe("round3 D2A wpg group transformation parse", () => {
  it("reads wpg:grpSpPr/a:xfrm rotation/flip into group.transformation degrees", () => {
    const result = parseDrawingRun(parseXml(xml), ctx);
    const group = (result as { wpgGroup?: { transformation: Record<string, unknown> } })?.wpgGroup;
    expect(group?.transformation).toMatchObject({
      width: 952500,
      height: 476250,
      rotation: 90,
      flipHorizontal: true,
      flipVertical: true,
    });
  });
});
