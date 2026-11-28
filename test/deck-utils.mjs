// Test-only helpers: load the engine in Node and clone slides inside a package
// (in the add-in, PowerPoint itself does the slide duplication).
import JSZip from "jszip";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";

export const deps = { JSZip, DOMParser, XMLSerializer };

/** Duplicate slide 1 of a single-slide pptx `count-1` times. Returns new zip bytes. */
export async function cloneFirstSlide(bytes, count) {
  const zip = await JSZip.loadAsync(bytes);
  const slideXml = await zip.file("ppt/slides/slide1.xml").async("string");
  const relsXml = (await zip.file("ppt/slides/_rels/slide1.xml.rels").async("string")).replace(
    /<Relationship[^>]*notesSlide[^>]*\/>/g,
    "",
  );
  let ct = await zip.file("[Content_Types].xml").async("string");
  let presRels = await zip.file("ppt/_rels/presentation.xml.rels").async("string");
  let pres = await zip.file("ppt/presentation.xml").async("string");
  const ids = [...pres.matchAll(/<p:sldId [^>]*id="(\d+)"/g)].map((m) => Number(m[1]));
  let nextId = Math.max(...ids) + 1;
  let add = "";
  for (let k = 2; k <= count; k++) {
    zip.file(`ppt/slides/slide${k}.xml`, slideXml);
    zip.file(`ppt/slides/_rels/slide${k}.xml.rels`, relsXml);
    ct = ct.replace(
      "</Types>",
      `<Override PartName="/ppt/slides/slide${k}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>`,
    );
    presRels = presRels.replace(
      "</Relationships>",
      `<Relationship Id="rIdGL${k}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${k}.xml"/></Relationships>`,
    );
    add += `<p:sldId id="${nextId++}" r:id="rIdGL${k}"/>`;
  }
  pres = pres.replace("</p:sldIdLst>", add + "</p:sldIdLst>");
  zip.file("[Content_Types].xml", ct);
  zip.file("ppt/_rels/presentation.xml.rels", presRels);
  zip.file("ppt/presentation.xml", pres);
  return zip.generateAsync({ type: "uint8array" });
}
