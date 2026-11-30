"use client";
// Reads a statement file in the browser into rows of cells. Nothing is uploaded until you press Import.
import { parseCsv } from "@/lib/holdings";
import { pdfPagesToRows } from "@/lib/statement";

export class NeedsPassword extends Error {
  constructor(public wrong: boolean) { super(wrong ? "That password didn't open the PDF" : "This PDF is password protected"); }
}

export async function readStatement(f: File, password?: string): Promise<unknown[][]> {
  const name = f.name.toLowerCase();
  if (name.endsWith(".pdf")) return readPdf(f, password);
  if (name.endsWith(".xlsx")) {
    try {
      const { default: readXlsx } = await import("read-excel-file");
      return (await readXlsx(f)) as unknown[][];
    } catch { /* some bank exports trip the small reader; the full one below handles them */ }
  }
  if (/\.xlsx?$/.test(name)) {
    // Older .xls files (and the HTML-in-.xls some banks send).
    const XLSX = await import("@e965/xlsx");
    const wb = XLSX.read(await f.arrayBuffer(), { type: "array", cellDates: true });
    return XLSX.utils.sheet_to_json<unknown[]>(wb.Sheets[wb.SheetNames[0]], { header: 1, raw: true, defval: "" });
  }
  const text = await f.text();
  // Some banks send tab- or semicolon-separated text.
  const first = text.split(/\r?\n/).slice(0, 30).join("\n");
  const sep = (first.match(/\t/g)?.length || 0) > (first.match(/,/g)?.length || 0) ? "\t" : (first.match(/;/g)?.length || 0) > (first.match(/,/g)?.length || 0) ? ";" : ",";
  return sep === "," ? parseCsv(text) : text.split(/\r?\n/).map((l) => l.split(sep).map((c) => c.replace(/^"|"$/g, "").trim()));
}

async function readPdf(f: File, password?: string): Promise<unknown[][]> {
  const pdfjs = await import("pdfjs-dist");
  pdfjs.GlobalWorkerOptions.workerSrc = new URL("pdfjs-dist/build/pdf.worker.min.mjs", import.meta.url).toString();
  let doc;
  try {
    doc = await pdfjs.getDocument({ data: new Uint8Array(await f.arrayBuffer()), password, isEvalSupported: false }).promise;
  } catch (e) {
    if ((e as Error)?.name === "PasswordException") throw new NeedsPassword(!!password);
    throw e;
  }
  const pages = [];
  for (let p = 1; p <= Math.min(doc.numPages, 100); p++) {
    const tc = await (await doc.getPage(p)).getTextContent();
    pages.push(tc.items.flatMap((it) => ("str" in it ? [{ str: it.str, x: it.transform[4], y: it.transform[5], w: it.width }] : [])));
  }
  await doc.destroy();
  return pdfPagesToRows(pages);
}
