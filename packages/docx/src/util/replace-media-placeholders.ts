/**
 * Replace relationship references in raw XML with `{fileName}` placeholders.
 *
 * Raw-XML passthrough paths (document background, mc:AlternateContent VML
 * fallback) carry VML/structured content verbatim. Their r:id / r:embed /
 * r:link references must be replaced with `{fileName}` placeholders and the
 * referenced media collected, so the compiler's placeholder pass registers the
 * media and resolves the placeholders into relationship ids. Otherwise the
 * carried source rIds dangle — they are not defined in the generated rels and
 * Word rejects the package as unreadable.
 */
import { decodePartPath, imageTypeFromPath } from "@office-open/core";

import type { DocxReadContext } from "../context";
import type { BackgroundRawMediaOptions } from "../parts/document/document-background/document-background";

const REL_ATTR_RE = /\br:(id|embed|link)="([^"]+)"/g;

export function replaceRelsWithPlaceholders(
  xml: string,
  ctx: DocxReadContext,
): { rawXml: string; rawMedia: BackgroundRawMediaOptions[] } {
  const rawMedia: BackgroundRawMediaOptions[] = [];
  const rawXml = xml.replace(REL_ATTR_RE, (match, attrName: string, rId: string) => {
    const rawPath = ctx.resolveRelationship(rId);
    if (!rawPath) return match;
    let mediaPath: string = rawPath;
    // chartEx/chartUserShapes (and chart/SmartArt XML parts) are opaque
    // passthrough parts, not image media: their r:id must survive verbatim so
    // the document rel is re-claimed at the same source id, never rewritten
    // into a {file} media placeholder (imageTypeFromPath would misclassify the
    // XML as a png).
    if (
      mediaPath.toLowerCase().endsWith(".xml") ||
      /(?:^|\/)charts\/(?:chartex|usershapes)\d*\.xml$/i.test(mediaPath)
    ) {
      // Preserve chartEx rawMedia for the layout projector (it renders the
      // common modern-chart families) while keeping the source r:id verbatim
      // so generation re-claims the chartEx relationship instead of rewriting
      // it into an image placeholder.
      if (/(?:^|\/)charts\/chartex\d*\.xml$/i.test(mediaPath)) {
        let data = ctx.getRaw(mediaPath);
        let resolvedPath = mediaPath;
        if (!data) {
          const decoded = decodePartPath(mediaPath);
          if (decoded !== mediaPath) {
            const decodedData = ctx.getRaw(decoded);
            if (decodedData) {
              data = decodedData;
              resolvedPath = decoded;
            }
          }
        }
        if (data) {
          const fileName = resolvedPath.split("/").pop() ?? resolvedPath;
          if (!rawMedia.some((m) => m.fileName === fileName)) {
            rawMedia.push({ fileName, data, type: imageTypeFromPath(resolvedPath) });
          }
        }
      }
      return match;
    }
    let data = ctx.getRaw(mediaPath);
    if (!data) {
      const decoded = decodePartPath(mediaPath);
      if (decoded !== mediaPath) {
        const decodedData = ctx.getRaw(decoded);
        if (decodedData) {
          data = decodedData;
          mediaPath = decoded;
        }
      }
    }
    if (!data) return match;
    const type = imageTypeFromPath(mediaPath);
    // Keep the source file name: a synthetic `prefix-rId.ext` name rewrites
    // the extension and drops the source [Content_Types] Default entry.
    const fileName = mediaPath.split("/").pop() ?? mediaPath;
    if (!rawMedia.some((m) => m.fileName === fileName)) {
      rawMedia.push({ fileName, data, type });
    }
    return `r:${attrName}="{${fileName}}"`;
  });
  return { rawXml, rawMedia };
}
