import { unzipSync } from "fflate";
import { describe, expect, it } from "vite-plus/test";

import { generateDocumentSync } from "./generate";
import { patchDocument } from "./patch";

const decoder = new TextDecoder();

function templateWith(text: string): Uint8Array {
  return generateDocumentSync({
    sections: [
      {
        children: [{ paragraph: { children: [{ text }] } }],
      },
    ],
  } as never) as Uint8Array;
}

function documentXml(bytes: Uint8Array): string {
  return decoder.decode((unzipSync(bytes) as Record<string, Uint8Array>)["word/document.xml"]);
}

const documentPatch = (text: string) => ({
  type: "document" as const,
  children: [{ paragraph: { children: [{ text }] } }],
});

describe("Round 4 Domain 2: office-open patch termination and recursion", () => {
  it("#28 terminates when the replacement contains its own placeholder", async () => {
    const output = (await patchDocument({
      outputType: "uint8array",
      data: templateWith("{{name}}"),
      placeholders: { name: documentPatch("{{name}}") },
    })) as Uint8Array;
    expect(documentXml(output)).toContain("{{name}}");
  }, 5_000);

  it("#27 recursive expands placeholders inserted for an earlier key", async () => {
    const output = (await patchDocument({
      outputType: "uint8array",
      data: templateWith("{{early}}"),
      recursive: true,
      placeholders: {
        late: documentPatch("resolved"),
        early: documentPatch("{{late}}"),
      },
    })) as Uint8Array;
    expect(documentXml(output)).toContain("resolved");
    expect(documentXml(output)).not.toContain("{{late}}");
  }, 5_000);
});
