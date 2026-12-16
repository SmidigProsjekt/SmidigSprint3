/* Small .xlsx reader for the browser, with no dependencies.

   An .xlsx file is a zip archive of XML files. This unzips it with
   the browser's built-in DecompressionStream and reads the cell values
   of every sheet. Formatting is ignored; formula cells give the value
   Excel last calculated.

   XlsxReader.read(arrayBuffer) ->
     { sheets: { "Sheet name": [[row 1 values], [row 2 values], …] }, date1904 }
   XlsxReader.serialToDate(number, date1904) -> Date (local time) */
const XlsxReader = (() => {
  const decoder = new TextDecoder();

  async function inflateRaw(bytes) {
    const stream = new Blob([bytes]).stream().pipeThrough(new DecompressionStream("deflate-raw"));
    return new Uint8Array(await new Response(stream).arrayBuffer());
  }

  /* Reads the zip's central directory; returns a lookup for file contents */
  function unzip(buffer) {
    const view = new DataView(buffer);
    const bytes = new Uint8Array(buffer);
    let end = -1;
    for (let i = bytes.length - 22; i >= Math.max(0, bytes.length - 65557); i--) {
      if (view.getUint32(i, true) === 0x06054b50) { end = i; break; }
    }
    if (end < 0) throw new Error("Filen er ikke en Excel-fil (.xlsx)");

    const files = new Map();
    let p = view.getUint32(end + 16, true);
    const count = view.getUint16(end + 10, true);
    for (let n = 0; n < count; n++) {
      if (view.getUint32(p, true) !== 0x02014b50) throw new Error("Excel-filen er skadet");
      const method = view.getUint16(p + 10, true);
      const size = view.getUint32(p + 20, true);
      const nameLen = view.getUint16(p + 28, true);
      const extraLen = view.getUint16(p + 30, true);
      const commentLen = view.getUint16(p + 32, true);
      const local = view.getUint32(p + 42, true);
      const name = decoder.decode(bytes.subarray(p + 46, p + 46 + nameLen));
      const start = local + 30 + view.getUint16(local + 26, true) + view.getUint16(local + 28, true);
      files.set(name, { method, data: bytes.subarray(start, start + size) });
      p += 46 + nameLen + extraLen + commentLen;
    }

    return async function text(name) {
      const file = files.get(name);
      if (!file) return null;
      if (file.method === 0) return decoder.decode(file.data);
      if (file.method === 8) return decoder.decode(await inflateRaw(file.data));
      throw new Error(`Ukjent komprimering i Excel-filen (${file.method})`);
    };
  }

  function parseXML(text, name) {
    const doc = new DOMParser().parseFromString(text, "application/xml");
    if (doc.getElementsByTagName("parsererror").length) throw new Error(`Excel-filen er skadet (${name})`);
    return doc;
  }
  const all = (node, tag) => Array.from(node.getElementsByTagNameNS("*", tag));
  const direct = (node, tag) => Array.from(node.children).find((c) => c.localName === tag);

  function columnIndex(ref) {
    const letters = /^[A-Z]+/.exec(ref || "");
    if (!letters) return null;
    let n = 0;
    for (const ch of letters[0]) n = n * 26 + ch.charCodeAt(0) - 64;
    return n - 1;
  }

  function cellValue(c, shared) {
    const type = c.getAttribute("t");
    const v = direct(c, "v")?.textContent;
    switch (type) {
      case "s": return shared[+v] ?? null;
      case "inlineStr": return all(c, "t").map((t) => t.textContent).join("");
      case "str": return v ?? "";
      case "b": return v === "1";
      case "e": return null; // #REF!, #VALUE! etc.
      case "d": return v ?? null;
      default: return v === undefined || v === "" ? null : Number(v);
    }
  }

  async function read(buffer) {
    const text = unzip(buffer);
    const workbookXML = await text("xl/workbook.xml");
    if (!workbookXML) throw new Error("Filen er ikke en Excel-fil (.xlsx)");
    const workbook = parseXML(workbookXML, "workbook");
    const pr = all(workbook, "workbookPr")[0];
    const date1904 = ["1", "true"].includes(pr?.getAttribute("date1904"));

    const rels = parseXML(await text("xl/_rels/workbook.xml.rels"), "rels");
    const targets = new Map(all(rels, "Relationship").map((r) => [r.getAttribute("Id"), r.getAttribute("Target")]));

    const sharedXML = await text("xl/sharedStrings.xml");
    const shared = sharedXML
      ? all(parseXML(sharedXML, "sharedStrings"), "si").map((si) =>
          all(si, "t").filter((t) => t.parentNode.localName !== "rPh").map((t) => t.textContent).join(""))
      : [];

    const sheets = {};
    for (const sheet of all(workbook, "sheet")) {
      const idAttr = Array.from(sheet.attributes).find((a) => a.localName === "id" && a !== sheet.getAttributeNode("sheetId"));
      const target = targets.get(idAttr?.value);
      if (!target) continue;
      const path = target.startsWith("/") ? target.slice(1) : `xl/${target.replace(/^\.\//, "")}`;
      const xml = await text(path);
      if (!xml) continue;

      const rows = [];
      let rowNumber = 0;
      for (const row of all(parseXML(xml, path), "row")) {
        rowNumber = +row.getAttribute("r") || rowNumber + 1;
        const values = [];
        let col = -1;
        for (const c of all(row, "c")) {
          col = columnIndex(c.getAttribute("r")) ?? col + 1;
          values[col] = cellValue(c, shared);
        }
        rows[rowNumber - 1] = Array.from(values, (v) => (v === undefined ? null : v));
      }
      sheets[sheet.getAttribute("name")] = Array.from(rows, (r) => r || []);
    }
    return { sheets, date1904 };
  }

  /* Excel stores dates as days since 1900 (or 1904 on old Mac files) */
  function serialToDate(serial, date1904 = false) {
    const minutes = Math.round((serial + (date1904 ? 1462 : 0)) * 1440);
    const utc = new Date(Date.UTC(1899, 11, 30) + minutes * 60000);
    return new Date(utc.getUTCFullYear(), utc.getUTCMonth(), utc.getUTCDate(), utc.getUTCHours(), utc.getUTCMinutes());
  }

  return { read, serialToDate };
})();
