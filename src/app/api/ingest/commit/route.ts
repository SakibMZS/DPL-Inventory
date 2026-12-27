import crypto from "node:crypto";
import { NextResponse } from "next/server";
import { getSupabaseAdmin } from "@/lib/supabase-admin";

type IncomingItem = {
  item_code: string;
  item_name: string;
  category: "RM" | "PM";
  sub_category: string;
};

function isPasswordValid(input: string, expected: string): boolean {
  const inputHash = crypto.createHash("sha256").update(input).digest();
  const expectedHash = crypto.createHash("sha256").update(expected).digest();
  return crypto.timingSafeEqual(inputHash, expectedHash);
}

export async function POST(request: Request) {
  try {
    const expectedPassword = process.env.EDIT_PASSWORD;
    if (!expectedPassword) {
      return NextResponse.json(
        { error: "EDIT_PASSWORD is not configured on the server." },
        { status: 500 }
      );
    }

    const body = await request.json();
    const password = String(body.password ?? "");
    if (!password || !isPasswordValid(password, expectedPassword)) {
      return NextResponse.json(
        { error: "Invalid password. Import denied." },
        { status: 401 }
      );
    }

    const rawItems = Array.isArray(body.items) ? body.items : [];
    if (rawItems.length === 0) {
      return NextResponse.json(
        { error: "No approved items provided." },
        { status: 400 }
      );
    }

    const cleanRows: IncomingItem[] = [];
    for (const row of rawItems) {
      const code = String(row?.item_code ?? "").trim();
      const name = String(row?.item_name ?? "").trim() || code;
      const cat = String(row?.category ?? "").trim().toUpperCase();
      const sub = String(row?.sub_category ?? "").trim();

      if (!code || (cat !== "RM" && cat !== "PM") || !sub) {
        return NextResponse.json(
          { error: `Invalid item payload for ${code || "(missing code)"}.` },
          { status: 400 }
        );
      }

      cleanRows.push({
        item_code: code,
        item_name: name,
        category: cat,
        sub_category: sub,
      });
    }

    const supabase = getSupabaseAdmin();
    const now = new Date().toISOString();
    const payload = cleanRows.map((r) => ({
      ...r,
      updated_at: now,
    }));

    const { error } = await supabase
      .from("inv_item_master")
      .upsert(payload, { onConflict: "item_code" });

    if (error) {
      return NextResponse.json({ error: error.message }, { status: 500 });
    }

    return NextResponse.json({ saved_count: cleanRows.length });
  } catch (err) {
    const message = err instanceof Error ? err.message : "Failed to save items";
    return NextResponse.json({ error: message }, { status: 500 });
  }
}
