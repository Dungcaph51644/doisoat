import fs from "node:fs/promises";
import JSZip from "jszip";
import { DOMParser } from "@xmldom/xmldom";
const parse = (s) => new DOMParser().parseFromString(s, "application/xml");
const nodes = (n, tag) => Array.from(n.getElementsByTagName(tag));
for (const name of process.argv.length > 2
  ? process.argv.slice(2)
  : ["template", "source"]) {
  const zip = await JSZip.loadAsync(
    await fs.readFile(`.private/fixtures/${name}.xlsx`),
  );
  const shared = zip.file("xl/sharedStrings.xml");
  const strings = shared
    ? nodes(parse(await shared.async("string")), "si").map((n) =>
        nodes(n, "t")
          .map((t) => t.textContent)
          .join(""),
      )
    : [];
  console.log("\nFILE", name);
  console.log("WORKBOOK", await zip.file("xl/workbook.xml").async("string"));
  console.log(
    "RELATIONSHIPS",
    await zip.file("xl/_rels/workbook.xml.rels").async("string"),
  );
  for (const f of Object.keys(zip.files).filter((f) =>
    /^xl\/worksheets\/sheet\d+\.xml$/.test(f),
  )) {
    const doc = parse(await zip.file(f).async("string"));
    console.log("\nSHEET", f);
    for (const tag of [
      "cols",
      "mergeCells",
      "printOptions",
      "pageMargins",
      "pageSetup",
      "rowBreaks",
      "autoFilter",
    ])
      console.log(
        tag,
        nodes(doc, tag)
          .map((n) => n.toString())
          .join(""),
      );
    for (const row of nodes(doc, "row")) {
      const values = nodes(row, "c")
        .map((c) => {
          const raw = nodes(c, "v")[0]?.textContent;
          const t = c.getAttribute("t");
          const val =
            t === "s"
              ? strings[+raw]
              : t === "inlineStr"
                ? nodes(c, "t")
                    .map((t) => t.textContent)
                    .join("")
                : raw;
          const f = nodes(c, "f")[0]?.textContent;
          return val || f
            ? `${c.getAttribute("r")}[s=${c.getAttribute("s")},t=${t}]=${val ?? ""}${f ? ` [=${f}]` : ""}`
            : "";
        })
        .filter(Boolean);
      if (values.length) console.log(values.join(" | "));
    }
  }
}
