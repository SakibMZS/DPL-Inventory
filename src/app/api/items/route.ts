import crypto from "node:crypto";
import { connection, NextResponse } from "next/server";
import { getSupabaseAdmin } from "@/lib/supabase-admin";

type ItemRow = {
  item_code: string;
  item_name: string;
  sub_category: string;
  category: "RM" | "PM";
  updated_at: string | null;
};

function isPasswordValid(input: string, expected: string): boolean {
  const inputHash = crypto.createHash("sha256").update(input).digest();
  const expectedHash = crypto.createHash("sha256").update(expected).digest();
  return crypto.timingSafeEqual(inputHash, expectedHash);
}

export async function GET() {
  await connection();

  try {
    const supabase = getSupabaseAdmin();
    const allRows: ItemRow[] = [];
    const pageSize = 1000;

    for (let from = 0; ; from += pageSize) {
      const { data, error } = await supabase
        .from("inv_item_master")
        .select("item_code, item_name, sub_category, category, updated_at")
        .order("category", { ascending: true })
        .order("sub_category", { ascending: true })
        .order("item_name", { ascending: true })
        .range(from, from + pageSize - 1);

      if (error) {
        return NextResponse.json({ error: error.message }, { status: 500 });
      }
      if (!data || data.length === 0) break;

      allRows.push(...(data as ItemRow[]));
      if (data.length < pageSize) break;
    }

    return NextResponse.json(
      { items: allRows },
      { headers: { "Cache-Control": "no-store" } }
    );
  } catch (err) {
    const message = err instanceof Error ? err.message : "Failed to load items";
    return NextResponse.json({ error: message }, { status: 500 });
  }
}

export async function PATCH(request: Request) {
  try {
    const expectedPassword = process.env.EDIT_PASSWORD;
    if (!expectedPassword) {
      return NextResponse.json(
        { error: "EDIT_PASSWORD is not configured on the server." },
        { status: 500 }
      );
    }

    const body = await request.json();
    const itemCode = String(body.item_code ?? "").trim();
    const category = String(body.category ?? "").trim().toUpperCase();
    const subCategory = String(body.sub_category ?? "").trim();
    const password = String(body.password ?? "");

    if (!password || !isPasswordValid(password, expectedPassword)) {
      return NextResponse.json(
        { error: "Invalid password. Edit denied." },
        { status: 401 }
      );
    }

    if (!itemCode) {
      return NextResponse.json(
        { error: "Item code is required." },
        { status: 400 }
      );
    }

    if (category !== "RM" && category !== "PM") {
      return NextResponse.json(
        { error: "Category must be RM or PM." },
        { status: 400 }
      );
    }

    if (!subCategory) {
      return NextResponse.json(
        { error: "Sub-category is required." },
        { status: 400 }
      );
    }

    const supabase = getSupabaseAdmin();
    const { data, error } = await supabase
      .from("inv_item_master")
      .update({
        category,
        sub_category: subCategory,
        updated_at: new Date().toISOString(),
      })
      .eq("item_code", itemCode)
      .select("item_code, item_name, sub_category, category, updated_at")
      .single();

    if (error) {
      const status = error.code === "PGRST116" ? 404 : 500;
      const msg = status === 404 ? "Item not found." : error.message;
      return NextResponse.json({ error: msg }, { status });
    }

    return NextResponse.json({ item: data });
  } catch (err) {
    const message = err instanceof Error ? err.message : "Failed to update item";
    return NextResponse.json({ error: message }, { status: 500 });
  }
}
