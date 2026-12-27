"use client";

import Link from "next/link";
import { FormEvent, useEffect, useMemo, useState } from "react";

type Category = "RM" | "PM";

type ItemRow = {
  item_code: string;
  item_name: string;
  sub_category: string;
  category: Category;
  updated_at: string | null;
};

const DEFAULT_SUB_CATEGORIES: Record<Category, string[]> = {
  RM: [
    "MB",
    "SFG",
    "FG",
    "Resin / Virgin RM",
    "Chips / Crush / Scrap",
    "Filler",
  ],
  PM: [
    "Carton",
    "Poly",
    "Sticker",
    "Label / IML",
    "Hardware / Component",
    "Other PM",
    "Barcode",
    "Bag",
    "MRP",
  ],
};

export default function InventoryCatalogPage() {
  const [items, setItems] = useState<ItemRow[]>([]);
  const [loading, setLoading] = useState(true);
  const [loadError, setLoadError] = useState("");

  const [search, setSearch] = useState("");
  const [categoryFilter, setCategoryFilter] = useState<"ALL" | Category>("ALL");
  const [subCategoryFilter, setSubCategoryFilter] = useState("ALL");

  const [editingItem, setEditingItem] = useState<ItemRow | null>(null);
  const [editCategory, setEditCategory] = useState<Category>("RM");
  const [editSubCategory, setEditSubCategory] = useState("");
  const [editPassword, setEditPassword] = useState("");
  const [saving, setSaving] = useState(false);
  const [editError, setEditError] = useState("");
  const [toast, setToast] = useState("");

  useEffect(() => {
    let active = true;
    async function load() {
      try {
        const res = await fetch("/api/items", { cache: "no-store" });
        const json = await res.json();
        if (!res.ok) throw new Error(json.error || "Failed to load items");
        if (active) setItems(json.items || []);
      } catch (err) {
        if (active) {
          setLoadError(
            err instanceof Error ? err.message : "Failed to load items"
          );
        }
      } finally {
        if (active) setLoading(false);
      }
    }
    load();
    return () => {
      active = false;
    };
  }, []);

  const subCategoriesByCategory = useMemo(() => {
    const sets: Record<Category, Set<string>> = {
      RM: new Set(DEFAULT_SUB_CATEGORIES.RM),
      PM: new Set(DEFAULT_SUB_CATEGORIES.PM),
    };
    for (const item of items) {
      if (item.category === "RM" || item.category === "PM") {
        sets[item.category].add(item.sub_category);
      }
    }
    return {
      RM: Array.from(sets.RM).sort(),
      PM: Array.from(sets.PM).sort(),
    };
  }, [items]);

  const filterSubCategories = useMemo(() => {
    if (categoryFilter === "ALL") {
      return Array.from(
        new Set([...subCategoriesByCategory.RM, ...subCategoriesByCategory.PM])
      ).sort();
    }
    return subCategoriesByCategory[categoryFilter];
  }, [categoryFilter, subCategoriesByCategory]);

  const filteredItems = useMemo(() => {
    const q = search.trim().toLowerCase();
    return items.filter((item) => {
      if (categoryFilter !== "ALL" && item.category !== categoryFilter) {
        return false;
      }
      if (
        subCategoryFilter !== "ALL" &&
        item.sub_category !== subCategoryFilter
      ) {
        return false;
      }
      if (!q) return true;
      return (
        item.item_code.toLowerCase().includes(q) ||
        item.item_name.toLowerCase().includes(q) ||
        item.sub_category.toLowerCase().includes(q)
      );
    });
  }, [items, search, categoryFilter, subCategoryFilter]);

  const counts = useMemo(() => {
    let rm = 0;
    let pm = 0;
    for (const item of items) {
      if (item.category === "RM") rm++;
      if (item.category === "PM") pm++;
    }
    return { total: items.length, rm, pm };
  }, [items]);

  function openEditModal(item: ItemRow) {
    setEditingItem(item);
    setEditCategory(item.category);
    setEditSubCategory(item.sub_category);
    setEditPassword("");
    setEditError("");
  }

  function closeEditModal() {
    setEditingItem(null);
    setEditPassword("");
    setEditError("");
  }

  function handleCategoryChange(nextCat: Category) {
    setEditCategory(nextCat);
    const options = subCategoriesByCategory[nextCat];
    if (!options.includes(editSubCategory)) {
      setEditSubCategory(options[0] || "");
    }
  }

  async function handleSave(e: FormEvent<HTMLFormElement>) {
    e.preventDefault();
    if (!editingItem) return;

    setSaving(true);
    setEditError("");
    try {
      const res = await fetch("/api/items", {
        method: "PATCH",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          item_code: editingItem.item_code,
          category: editCategory,
          sub_category: editSubCategory,
          password: editPassword,
        }),
      });
      const json = await res.json();
      if (!res.ok) throw new Error(json.error || "Update failed");

      const updated: ItemRow = json.item;
      setItems((prev) =>
        prev.map((row) =>
          row.item_code === updated.item_code ? updated : row
        )
      );
      setToast(
        `Updated ${updated.item_code} -> ${updated.category} / ${updated.sub_category}`
      );
      setTimeout(() => setToast(""), 3500);
      closeEditModal();
    } catch (err) {
      setEditError(err instanceof Error ? err.message : "Update failed");
    } finally {
      setSaving(false);
    }
  }

  return (
    <main className="min-h-screen bg-slate-50 px-4 py-8 text-slate-900">
      <div className="mx-auto max-w-6xl space-y-6">
        <header className="flex flex-wrap items-end justify-between gap-4">
          <div>
            <h1 className="text-2xl font-semibold tracking-tight">
              DPL Inventory Item Master
            </h1>
            <p className="text-sm text-slate-600">
              View categories and sub-categories. Password required to edit.
            </p>
          </div>
          <Link href="/import" className="rounded-lg bg-slate-900 px-3.5 py-2 text-sm font-medium text-white hover:bg-slate-800">Import &amp; Triage</Link>
          {toast && (
            <div className="rounded-lg border border-emerald-200 bg-emerald-50 px-3 py-2 text-sm text-emerald-800">
              {toast}
            </div>
          )}
        </header>

        <section className="grid grid-cols-1 gap-3 sm:grid-cols-3">
          <div className="rounded-xl border border-slate-200 bg-white p-4">
            <div className="text-xs font-medium uppercase text-slate-500">
              Total Items
            </div>
            <div className="mt-1 text-2xl font-semibold">{counts.total}</div>
          </div>
          <div className="rounded-xl border border-slate-200 bg-white p-4">
            <div className="text-xs font-medium uppercase text-slate-500">
              RM (Incl. MB, SFG, FG)
            </div>
            <div className="mt-1 text-2xl font-semibold text-blue-700">
              {counts.rm}
            </div>
          </div>
          <div className="rounded-xl border border-slate-200 bg-white p-4">
            <div className="text-xs font-medium uppercase text-slate-500">
              PM (Packaging)
            </div>
            <div className="mt-1 text-2xl font-semibold text-amber-700">
              {counts.pm}
            </div>
          </div>
        </section>

        <section className="grid grid-cols-1 gap-3 rounded-xl border border-slate-200 bg-white p-4 md:grid-cols-4">
          <input
            type="text"
            value={search}
            onChange={(e) => setSearch(e.target.value)}
            placeholder="Search item code, name, or sub-category..."
            className="rounded-lg border border-slate-300 bg-white px-3 py-2 text-sm text-slate-900 outline-none focus:border-blue-500 md:col-span-2"
          />
          <select
            value={categoryFilter}
            onChange={(e) => {
              const next = e.target.value as "ALL" | Category;
              setCategoryFilter(next);
              setSubCategoryFilter("ALL");
            }}
            className="rounded-lg border border-slate-300 bg-white px-3 py-2 text-sm text-slate-900 outline-none focus:border-blue-500"
          >
            <option value="ALL">All Categories</option>
            <option value="RM">RM</option>
            <option value="PM">PM</option>
          </select>
          <select
            value={subCategoryFilter}
            onChange={(e) => setSubCategoryFilter(e.target.value)}
            className="rounded-lg border border-slate-300 bg-white px-3 py-2 text-sm text-slate-900 outline-none focus:border-blue-500"
          >
            <option value="ALL">All Sub-Categories</option>
            {filterSubCategories.map((sub) => (
              <option key={sub} value={sub}>
                {sub}
              </option>
            ))}
          </select>
        </section>

        <section className="overflow-hidden rounded-xl border border-slate-200 bg-white">
          {loading ? (
            <div className="p-8 text-center text-sm text-slate-500">
              Loading item master...
            </div>
          ) : loadError ? (
            <div className="p-8 text-center text-sm text-red-600">
              {loadError}
            </div>
          ) : (
            <>
              <div className="border-b border-slate-200 px-4 py-2 text-xs text-slate-500">
                Showing {filteredItems.length} of {items.length} items
              </div>
              <div className="overflow-x-auto">
                <table className="w-full text-left text-sm">
                  <thead className="bg-slate-100 text-xs uppercase text-slate-600">
                    <tr>
                      <th className="px-4 py-3">Item Code</th>
                      <th className="px-4 py-3">Item Name</th>
                      <th className="px-4 py-3">Sub-Category</th>
                      <th className="px-4 py-3">Category</th>
                      <th className="px-4 py-3 text-right">Action</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {filteredItems.map((item) => (
                      <tr key={item.item_code} className="hover:bg-slate-50">
                        <td className="whitespace-nowrap px-4 py-2.5 font-mono text-xs text-slate-700">
                          {item.item_code}
                        </td>
                        <td className="px-4 py-2.5 text-slate-900">
                          {item.item_name}
                        </td>
                        <td className="whitespace-nowrap px-4 py-2.5">
                          <span className="rounded-md bg-slate-100 px-2 py-0.5 text-xs font-medium text-slate-700">
                            {item.sub_category}
                          </span>
                        </td>
                        <td className="whitespace-nowrap px-4 py-2.5">
                          <span
                            className={`rounded-md px-2 py-0.5 text-xs font-semibold ${
                              item.category === "RM"
                                ? "bg-blue-50 text-blue-700"
                                : "bg-amber-50 text-amber-700"
                            }`}
                          >
                            {item.category}
                          </span>
                        </td>
                        <td className="whitespace-nowrap px-4 py-2.5 text-right">
                          <button
                            onClick={() => openEditModal(item)}
                            className="rounded-md border border-slate-300 bg-white px-2.5 py-1 text-xs font-medium text-slate-700 hover:bg-slate-100"
                          >
                            Edit
                          </button>
                        </td>
                      </tr>
                    ))}
                    {filteredItems.length === 0 && (
                      <tr>
                        <td
                          colSpan={5}
                          className="px-4 py-8 text-center text-sm text-slate-500"
                        >
                          No matching items found.
                        </td>
                      </tr>
                    )}
                  </tbody>
                </table>
              </div>
            </>
          )}
        </section>
      </div>

      {editingItem && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/40 p-4">
          <div className="w-full max-w-md rounded-xl bg-white p-6 shadow-xl">
            <h2 className="text-lg font-semibold text-slate-900">
              Edit Item Classification
            </h2>
            <p className="mt-1 text-xs text-slate-600">
              <span className="font-mono font-semibold">
                {editingItem.item_code}
              </span>{" "}
              — {editingItem.item_name}
            </p>

            <form onSubmit={handleSave} className="mt-4 space-y-4">
              <div>
                <label className="mb-1 block text-xs font-medium text-slate-700">
                  Category
                </label>
                <select
                  value={editCategory}
                  onChange={(e) =>
                    handleCategoryChange(e.target.value as Category)
                  }
                  className="w-full rounded-lg border border-slate-300 bg-white px-3 py-2 text-sm text-slate-900"
                >
                  <option value="RM">RM</option>
                  <option value="PM">PM</option>
                </select>
              </div>

              <div>
                <label className="mb-1 block text-xs font-medium text-slate-700">
                  Sub-Category
                </label>
                <select
                  value={editSubCategory}
                  onChange={(e) => setEditSubCategory(e.target.value)}
                  className="w-full rounded-lg border border-slate-300 bg-white px-3 py-2 text-sm text-slate-900"
                >
                  {subCategoriesByCategory[editCategory].map((sub) => (
                    <option key={sub} value={sub}>
                      {sub}
                    </option>
                  ))}
                </select>
              </div>

              <div>
                <label className="mb-1 block text-xs font-medium text-slate-700">
                  Edit Password
                </label>
                <input
                  type="password"
                  required
                  value={editPassword}
                  onChange={(e) => setEditPassword(e.target.value)}
                  placeholder="Enter password to save changes"
                  className="w-full rounded-lg border border-slate-300 bg-white px-3 py-2 text-sm text-slate-900"
                />
              </div>

              {editError && (
                <div className="rounded-lg border border-red-200 bg-red-50 px-3 py-2 text-xs text-red-700">
                  {editError}
                </div>
              )}

              <div className="flex justify-end gap-2 pt-2">
                <button
                  type="button"
                  onClick={closeEditModal}
                  className="rounded-lg border border-slate-300 px-3 py-2 text-sm font-medium text-slate-700 hover:bg-slate-100"
                >
                  Cancel
                </button>
                <button
                  type="submit"
                  disabled={saving}
                  className="rounded-lg bg-blue-600 px-4 py-2 text-sm font-medium text-white hover:bg-blue-700 disabled:opacity-60"
                >
                  {saving ? "Saving..." : "Save Change"}
                </button>
              </div>
            </form>
          </div>
        </div>
      )}
    </main>
  );
}
