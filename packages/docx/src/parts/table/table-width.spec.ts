import { describe, expect, it } from "vite-plus/test";

import { stringifyTableProperties } from "./stringify";
import { widthFiftiethsToPct, widthPctToFiftieths } from "./table-width";

describe("widthPctToFiftieths", () => {
  it("converts a percentage number to fiftieths (100 → 5000)", () => {
    expect(widthPctToFiftieths(100)).toBe(5000);
    expect(widthPctToFiftieths(50)).toBe(2500);
    expect(widthPctToFiftieths(0)).toBe(0);
  });

  it("converts a percentage string to fiftieths", () => {
    expect(widthPctToFiftieths("100%")).toBe(5000);
    expect(widthPctToFiftieths("50%")).toBe(2500);
  });

  it("passes UniversalMeasure through unchanged", () => {
    expect(widthPctToFiftieths("5cm")).toBe("5cm");
    expect(widthPctToFiftieths("2in")).toBe("2in");
  });

  it("handles negative percentages", () => {
    expect(widthPctToFiftieths(-100)).toBe(-5000);
  });
});

describe("widthFiftiethsToPct", () => {
  it("converts fiftieths to a percentage when type is pct", () => {
    expect(widthFiftiethsToPct(5000, "percent")).toBe(100);
    expect(widthFiftiethsToPct(2500, "percent")).toBe(50);
    expect(widthFiftiethsToPct(0, "percent")).toBe(0);
  });

  it("returns the raw size when type is not pct", () => {
    expect(widthFiftiethsToPct(5000, "twips")).toBe(5000);
    expect(widthFiftiethsToPct(5000, undefined)).toBe(5000);
    // A non-number size (e.g. UniversalMeasure) is passed through even for pct.
    expect(widthFiftiethsToPct("5cm", "percent")).toBe("5cm");
  });

  it("handles negative fiftieths", () => {
    expect(widthFiftiethsToPct(-5000, "percent")).toBe(-100);
  });
});

describe("stringifyTableProperties width guard", () => {
  it("omits w:w without throwing when size is undefined", () => {
    const xml = stringifyTableProperties({
      width: { size: undefined as unknown as number, type: "auto" },
      indent: { size: undefined as unknown as number, type: "dxa" },
    });
    expect(xml).toContain('<w:tblW w:type="auto"/>');
    expect(xml).toContain('<w:tblInd w:type="dxa"/>');
  });
});
