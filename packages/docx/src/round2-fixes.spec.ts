// Round 2 audit regressions for office-open DOCX fixes (#41, #46).
import { parse as parseXml } from "@office-open/xml";
import { unzipSync } from "fflate";
import { describe, expect, it } from "vite-plus/test";

import { generateDocumentSync } from "./generate";
import { stringifySdtPr } from "./parts/bodychildren";
import { parseSdtProperties } from "./parts/sdt/sdt-parse";

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const decoder = new TextDecoder();

function documentXml(options: unknown): string {
  const bytes = generateDocumentSync(options as never) as Uint8Array;
  return decoder.decode((unzipSync(bytes) as Record<string, Uint8Array>)["word/document.xml"]);
}

function revisionIds(xml: string): string[] {
  return [
    ...xml.matchAll(
      /<w:(?:ins|del|moveFrom|moveTo|cellIns|cellDel|cellMerge|cellSplit|rPrChange|pPrChange|trPrChange|tcPrChange|sectPrChange|tblPrChange|tblGridChange)\b[^>]*w:id="(\d+)"/g,
    ),
  ].map((m) => m[1]!);
}

const rev = (id: number) => ({ id, author: "Ada", date: "2026-01-01T00:00:00Z" });

describe("dedupeRevisionIds", () => {
  it("keeps distinct original revision ids (one ins id=5 and one del id=7)", () => {
    const xml = documentXml({
      sections: [
        {
          children: [
            {
              paragraph: {
                children: [
                  { insertion: { ...rev(5), children: [{ text: "a" }] } },
                  { deletion: { ...rev(7), children: [{ text: "b" }] } },
                ],
              },
            },
          ],
        },
      ],
    });
    expect(revisionIds(xml)).toEqual(["5", "7"]);
  });

  it("keeps the first occurrence of a duplicated id and renumbers only later duplicates", () => {
    const xml = documentXml({
      sections: [
        {
          children: [
            {
              paragraph: {
                children: [
                  { insertion: { ...rev(5), children: [{ text: "a" }] } },
                  { insertion: { ...rev(5), children: [{ text: "b" }] } },
                  { deletion: { ...rev(7), children: [{ text: "c" }] } },
                ],
              },
            },
          ],
        },
      ],
    });
    const ids = revisionIds(xml);
    expect(ids).toHaveLength(3);
    expect(ids[0]).toBe("5");
    expect(ids[1]).not.toBe("5");
    expect(ids[2]).toBe("7");
    expect(new Set(ids).size).toBe(3);
  });
});

describe("SDT date properties", () => {
  it("parses w:dateFormat/w:lid from w:val and stringifies them back", () => {
    const xml =
      `<w:sdtPr ${W}><w:date w:fullDate="2026-01-02T00:00:00Z">` +
      '<w:dateFormat w:val="yyyy-MM-dd"/><w:lid w:val="en-US"/>' +
      '<w:storeMappedDataAs w:val="dateTime"/><w:calendar w:val="gregorian"/>' +
      "</w:date></w:sdtPr>";
    const el = parseXml(xml).elements?.[0];
    if (!el) throw new Error("parsed document has no root element");
    const props = parseSdtProperties(el);
    expect(props.date).toMatchObject({
      dateFormat: "yyyy-MM-dd",
      languageId: "en-US",
      storeMappedDataAs: "dateTime",
      calendar: "gregorian",
      fullDate: "2026-01-02T00:00:00Z",
    });
    const out = stringifySdtPr(props);
    expect(out).toContain('<w:dateFormat w:val="yyyy-MM-dd"/>');
    expect(out).toContain('<w:lid w:val="en-US"/>');
  });
});
