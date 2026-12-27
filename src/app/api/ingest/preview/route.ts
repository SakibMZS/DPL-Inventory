import { connection, NextResponse } from "next/server";
import * as XLSX from "xlsx";
import { getSupabaseAdmin } from "@/lib/supabase-admin";
import {
  ClassificationSuggestion,
  suggestClassification,
} from "@/lib/classify";

type ParsedRow = {
  item_code: string;
  item_name: string;
  uom: string;
  source_file: string;
};

type UnseenItem = {
  item_code: string;
  item_name: string;
  uom: string;
  sources: string[];
  occurrence_count: number;
  suggestion: ClassificationSuggestion;
};

function normalizeHeader(h: unknown): string {
  return String(h ?? "")
    .toLowerCase()
    .replace(/[^a-z0-9]/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}

function extractRowsFromBuffer(
  buffer: Buffer,
  fileName: string
): ParsedRow[] {
  const lower = fileName.toLowerCase();
  const rows: ParsedRow[] = [];

  if (lower.endsWith(".tsv")) {
    const text = buffer.toString("utf8");
    const lines = text.split(/\r?\n/).filter((l) => l.trim().length > 0);
    if (lines.length < 2) return rows;

    const headers = lines[0].split("\t").map(normalizeHeader);
    const codeIdx = headers.findIndex((h) => h === "item" || h.includes("item code"));
    const nameIdx = headers.findIndex(
      (h) => h.includes("description") || h.includes("item name")
    );
    const uomIdx = headers.findIndex(
      (h) => h === "primary uom" || h === "uom" || h.includes("uom")
    );

    if (codeIdx === -1) return rows;

    for (let i = 1; i < lines.length; i++) {
      const cols = lines[i].split("\t");
      const code = String(cols[codeIdx] ?? "").trim();
      if (!code) continue;
      const name =
        nameIdx >= 0 ? String(cols[nameIdx] ?? "").trim() : "";
      const uom = uomIdx >= 0 ? String(cols[uomIdx] ?? "").trim() : "";
      rows.push({ item_code: code, item_name: name || code, uom, source_file: fileName });
    }
    return rows;
  }

  let workbook: XLSX.WorkBook;
  try {
    workbook = XLSX.read(buffer, { type: "buffer" });
  } catch {
    return rows;
  }

  for (const sheetName of workbook.SheetNames) {
    const sheet = workbook.Sheets[sheetName];
    if (!sheet) continue;
    const matrix = XLSX.utils.sheet_to_json<unknown[]>(sheet, {
      header: 1,
      defval: "",
    });
    if (!matrix || matrix.length < 2) continue;

    // Find header row within first 10 rows
    let headerRowIdx = -1;
    let codeCol = -1;
    let nameCol = -1;
    let uomCol = -1;

    for (let r = 0; r < Math.min(matrix.length, 10); r++) {
      const norm = matrix[r].map(normalizeHeader);
      const cIdx = norm.findIndex(
        (h) =>
          h === "item code" ||
          h === "item" ||
          h === "item id" ||
          h.includes("item code")
      );
      if (cIdx !== -1) {
        headerRowIdx = r;
        codeCol = cIdx;
        nameCol = norm.findIndex(
          (h) =>
            h.includes("item description") ||
            h.includes("item name") ||
            h === "description" ||
            h === "item names"
        );
        uomCol = norm.findIndex(
          (h) => h === "uom" || h === "unit" || h.includes("primary uom")
        );
        break;
      }
    }

    if (headerRowIdx === -1 || codeCol === -1) continue;

    for (let r = headerRowIdx + 1; r < matrix.length; r++) {
      const row = matrix[r];
      const code = String(row[codeCol] ?? "").trim();
      if (!code || code.toLowerCase().includes("total")) continue;
      const name =
        nameCol >= 0 ? String(row[nameCol] ?? "").trim() : "";
      const uom = uomCol >= 0 ? String(row[uomCol] ?? "").trim() : "";
      rows.push({
        item_code: code,
        item_name: name || code,
        uom,
        source_file: `${fileName} (${sheetName})`,
      });
    }
  }

  return rows;
}

export async function POST(request: Request) {
  await connection();

  try {
    const formData = await request.formData();
    const files = formData.getAll("files").filter((f): f is File => f instanceof File);

    if (files.length === 0) {
      return NextResponse.json(
        { error: "Please upload at least one ERP file (.tsv, .xlsx, or .xls)." },
        { status: 400 }
      );
    }

    const parsed: ParsedRow[] = [];
    const fileSummaries: { name: string; rows_parsed: number }[] = [];

    for (const file of files) {
      const buf = Buffer.from(await file.arrayBuffer());
      const rows = extractRowsFromBuffer(buf, file.name);
      parsed.push(...rows);
      fileSummaries.push({ name: file.name, rows_parsed: rows.length });
    }

    const supabase = getSupabaseAdmin();
    const knownCodes = new Set<string>();
    const pageSize = 1000;

    for (let from = 0; ; from += pageSize) {
      const { data, error } = await supabase
        .from("inv_item_master")
        .select("item_code")
        .range(from, from + pageSize - 1);

      if (error) {
        return NextResponse.json({ error: error.message }, { status: 500 });
      }
      if (!data || data.length === 0) break;
      for (const row of data) {
        knownCodes.add(String(row.item_code).trim());
      }
      if (data.length < pageSize) break;
    }

    const uniqueIncoming = new Set<string>();
    const matchedCodes = new Set<string>();
    const unseenMap = new Map<string, UnseenItem>();

    for (const row of parsed) {
      uniqueIncoming.add(row.item_code);
      if (knownCodes.has(row.item_code)) {
        matchedCodes.add(row.item_code);
        continue;
      }

      const existing = unseenMap.get(row.item_code);
      if (existing) {
        existing.occurrence_count += 1;
        if (!existing.sources.includes(row.source_file)) {
          existing.sources.push(row.source_file);
        }
        if (existing.item_name === existing.item_code && row.item_name !== row.item_code) {
          existing.item_name = row.item_name;
          existing.suggestion = suggestClassification(row.item_name, row.uom);
        }
      } else {
        unseenMap.set(row.item_code, {
          item_code: row.item_code,
          item_name: row.item_name,
          uom: row.uom,
          sources: [row.source_file],
          occurrence_count: 1,
          suggestion: suggestClassification(row.item_name, row.uom),
        });
      }
    }

    const unseenItems = Array.from(unseenMap.values()).sort((a, b) =>
      a.item_code.localeCompare(b.item_code)
    );

    return NextResponse.json({
      files: fileSummaries,
      total_rows_parsed: parsed.length,
      unique_codes_found: uniqueIncoming.size,
      matched_count: matchedCodes.size,
      unseen_count: unseenItems.length,
      unseen_items: unseenItems,
    });
  } catch (err) {
    const message = err instanceof Error ? err.message : "Failed to preview files";
    return NextResponse.json({ error: message }, { status: 500 });
  }
}
