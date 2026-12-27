"use client";

import Link from "next/link";
import { FormEvent, useMemo, useState } from "react";

type Category = "RM" | "PM";

type Suggestion = {
  category: Category;
  sub_category: string;
  confidence: "high" | "medium" | "low";
  reason: string;
};

type UnseenItem = {
  item_code: string;
  item_name: string;
  uom: string;
  sources: string[];
  occurrence_count: number;
  suggestion: Suggestion;
};

type FileSummary = {
  name: string;
  rows_parsed: number;
};

type PreviewResponse = {
  files: FileSummary[];
  total_rows_parsed: number;
  unique_codes_found: number;
  matched_count: number;
  unseen_count: number;
  unseen_items: UnseenItem[];
};

type DraftDecision = {
  selected: boolean;
  category: Category;
  sub_category: string;
};

const SUB_CATEGORIES: Record<Category, string[]> = {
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

export default function ImportTriagePage() {
  const [files, setFiles] = useState<File[]>([]);
  const [analyzing, setAnalyzing] = useState(false);
  const [error, setError] = useState("");
  const [preview, setPreview] = useState<PreviewResponse | null>(null);
  const [decisions, setDecisions] = useState<Record<string, DraftDecision>>({});

  const [password, setPassword] = useState("");
  const [committing, setCommitting] = useState(false);
  const [commitMessage, setCommitMessage] = useState("");

  async function handlePreview(e: FormEvent<HTMLFormElement>) {
    e.preventDefault();
    if (files.length === 0) {
      setError("Select at least one ERP file (.tsv, .xlsx, or .xls).");
      return;
    }

    setAnalyzing(true);
    setError("");
    setCommitMessage("");

    try {
      const formData = new FormData();
      for (const file of files) {
        formData.append("files", file);
      }

      const res = await fetch("/api/ingest/preview", {
        method: "POST",
        body: formData,
      });
      const json = await res.json();
      if (!res.ok) throw new Error(json.error || "Preview failed");

      const data = json as PreviewResponse;
      setPreview(data);

      const nextDecisions: Record<string, DraftDecision> = {};
      for (const item of data.unseen_items) {
        nextDecisions[item.item_code] = {
          selected: true,
          category: item.suggestion.category,
          sub_category: item.suggestion.sub_category,
        };
      }
      setDecisions(nextDecisions);
    } catch (err) {
      setError(err instanceof Error ? err.message : "Preview failed");
    } finally {
      setAnalyzing(false);
    }
  }

  function toggleAll(selected: boolean) {
    if (!preview) return;
    setDecisions((prev) => {
      const copy = { ...prev };
      for (const item of preview.unseen_items) {
        const cur = copy[item.item_code] ?? {
          selected,
          category: item.suggestion.category,
          sub_category: item.suggestion.sub_category,
        };
        copy[item.item_code] = { ...cur, selected };
      }
      return copy;
    });
  }

  function updateItem(code: string, patch: Partial<DraftDecision>) {
    setDecisions((prev) => {
      const cur = prev[code];
      if (!cur) return prev;
      return { ...prev, [code]: { ...cur, ...patch } };
    });
  }

  const approvedCount = useMemo(() => {
    if (!preview) return 0;
    return preview.unseen_items.filter(
      (item) => decisions[item.item_code]?.selected
    ).length;
  }, [preview, decisions]);

  async function handleCommit() {
    if (!preview) return;

    const toSave = preview.unseen_items
      .filter((item) => decisions[item.item_code]?.selected)
      .map((item) => {
        const d = decisions[item.item_code];
        return {
          item_code: item.item_code,
          item_name: item.item_name,
          category: d.category,
          sub_category: d.sub_category,
        };
      });

    if (toSave.length === 0) {
      setError("Select at least one unseen item to save.");
      return;
    }

    setCommitting(true);
    setError("");
    setCommitMessage("");

    try {
      const res = await fetch("/api/ingest/commit", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          password,
          items: toSave,
        }),
      });
      const json = await res.json();
      if (!res.ok) throw new Error(json.error || "Commit failed");

      setCommitMessage(
        `Saved ${json.saved_count} approved item(s) into inv_item_master.`
      );
      setPassword("");

      const savedSet = new Set(toSave.map((x) => x.item_code));
      setPreview((prev) =>
        prev
          ? {
              ...prev,
              matched_count: prev.matched_count + savedSet.size,
              unseen_count: Math.max(0, prev.unseen_count - savedSet.size),
              unseen_items: prev.unseen_items.filter(
                (i) => !savedSet.has(i.item_code)
              ),
            }
          : null
      );
    } catch (err) {
      setError(err instanceof Error ? err.message : "Commit failed");
    } finally {
      setCommitting(false);
    }
  }

  return (
    <main className="min-h-screen bg-slate-50 px-4 py-8 text-slate-900">
      <div className="mx-auto max-w-6xl space-y-6">
        <header className="flex flex-wrap items-center justify-between gap-4">
          <div>
            <h1 className="text-2xl font-semibold tracking-tight">
              ERP Upload &amp; Unseen-Item Triage
            </h1>
            <p className="text-sm text-slate-600">
              Upload PB0/P31/IR/Batch ERP files to diff against{" "}
              <code className="font-mono text-xs">inv_item_master</code> and
              review rule-suggested classifications.
            </p>
          </div>
          <Link
            href="/"
            className="rounded-lg border border-slate-300 bg-white px-3.5 py-2 text-sm font-medium text-slate-700 hover:bg-slate-100"
          >
            Back to Item Master
          </Link>
        </header>

        <form
          onSubmit={handlePreview}
          className="space-y-4 rounded-xl border border-slate-200 bg-white p-5"
        >
          <div className="flex flex-wrap items-center justify-between gap-3">
            <div>
              <h2 className="text-sm font-semibold text-slate-900">
                1. Select ERP Files (up to 6: PB0, P31, IR, Batch .tsv)
              </h2>
              <p className="text-xs text-slate-500">
                Accepted formats: .tsv, .xlsx, .xls (including Oracle HTML
                exports)
              </p>
            </div>
            <button
              type="submit"
              disabled={analyzing}
              className="rounded-lg bg-blue-600 px-4 py-2 text-sm font-medium text-white hover:bg-blue-700 disabled:opacity-60"
            >
              {analyzing ? "Analyzing..." : "Preview Unseen Items"}
            </button>
          </div>

          <input
            type="file"
            multiple
            accept=".tsv,.xlsx,.xls"
            onChange={(e) => setFiles(Array.from(e.target.files ?? []))}
            className="block w-full rounded-lg border border-dashed border-slate-300 bg-slate-50 px-3 py-3 text-sm text-slate-700"
          />

          {files.length > 0 && (
            <div className="text-xs text-slate-600">
              Selected ({files.length}):{" "}
              {files.map((f) => f.name).join(", ")}
            </div>
          )}

          {error && (
            <div className="rounded-lg border border-red-200 bg-red-50 px-3 py-2 text-xs text-red-700">
              {error}
            </div>
          )}

          {commitMessage && (
            <div className="rounded-lg border border-emerald-200 bg-emerald-50 px-3 py-2 text-xs text-emerald-800">
              {commitMessage}
            </div>
          )}
        </form>

        {preview && (
          <>
            <section className="grid grid-cols-2 gap-3 sm:grid-cols-4">
              <div className="rounded-xl border border-slate-200 bg-white p-4">
                <div className="text-xs uppercase text-slate-500">
                  Rows Parsed
                </div>
                <div className="mt-1 text-xl font-semibold">
                  {preview.total_rows_parsed}
                </div>
              </div>
              <div className="rounded-xl border border-slate-200 bg-white p-4">
                <div className="text-xs uppercase text-slate-500">
                  Unique Codes
                </div>
                <div className="mt-1 text-xl font-semibold">
                  {preview.unique_codes_found}
                </div>
              </div>
              <div className="rounded-xl border border-slate-200 bg-white p-4">
                <div className="text-xs uppercase text-slate-500">
                  Already Matched
                </div>
                <div className="mt-1 text-xl font-semibold text-emerald-700">
                  {preview.matched_count}
                </div>
              </div>
              <div className="rounded-xl border border-slate-200 bg-white p-4">
                <div className="text-xs uppercase text-slate-500">
                  Unseen Items
                </div>
                <div className="mt-1 text-xl font-semibold text-amber-700">
                  {preview.unseen_count}
                </div>
              </div>
            </section>

            <section className="space-y-4 rounded-xl border border-slate-200 bg-white p-5">
              <div className="flex flex-wrap items-center justify-between gap-3">
                <div className="flex items-center gap-2">
                  <button
                    type="button"
                    onClick={() => toggleAll(true)}
                    className="rounded-md border border-slate-300 px-2.5 py-1 text-xs font-medium text-slate-700 hover:bg-slate-100"
                  >
                    Select All
                  </button>
                  <button
                    type="button"
                    onClick={() => toggleAll(false)}
                    className="rounded-md border border-slate-300 px-2.5 py-1 text-xs font-medium text-slate-700 hover:bg-slate-100"
                  >
                    Deselect All
                  </button>
                  <span className="text-xs text-slate-500">
                    {approvedCount} approved to save
                  </span>
                </div>

                <div className="flex flex-wrap items-center gap-2">
                  <input
                    type="password"
                    value={password}
                    onChange={(e) => setPassword(e.target.value)}
                    placeholder="Edit password"
                    className="rounded-lg border border-slate-300 px-3 py-1.5 text-sm"
                  />
                  <button
                    type="button"
                    disabled={committing || approvedCount === 0}
                    onClick={handleCommit}
                    className="rounded-lg bg-emerald-600 px-4 py-1.5 text-sm font-medium text-white hover:bg-emerald-700 disabled:opacity-60"
                  >
                    {committing
                      ? "Saving..."
                      : `Approve & Save (${approvedCount})`}
                  </button>
                </div>
              </div>

              <div className="overflow-x-auto">
                <table className="w-full text-left text-sm">
                  <thead className="bg-slate-100 text-xs uppercase text-slate-600">
                    <tr>
                      <th className="px-3 py-2.5">Save</th>
                      <th className="px-3 py-2.5">Code</th>
                      <th className="px-3 py-2.5">Item Name</th>
                      <th className="px-3 py-2.5">Category</th>
                      <th className="px-3 py-2.5">Sub-Category</th>
                      <th className="px-3 py-2.5">Rule Hint</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {preview.unseen_items.map((item) => {
                      const d = decisions[item.item_code] ?? {
                        selected: true,
                        category: item.suggestion.category,
                        sub_category: item.suggestion.sub_category,
                      };
                      const subs = SUB_CATEGORIES[d.category];
                      return (
                        <tr key={item.item_code}>
                          <td className="px-3 py-2">
                            <input
                              type="checkbox"
                              checked={d.selected}
                              onChange={(e) =>
                                updateItem(item.item_code, {
                                  selected: e.target.checked,
                                })
                              }
                            />
                          </td>
                          <td className="whitespace-nowrap px-3 py-2 font-mono text-xs">
                            {item.item_code}
                          </td>
                          <td className="px-3 py-2">{item.item_name}</td>
                          <td className="px-3 py-2">
                            <select
                              value={d.category}
                              onChange={(e) => {
                                const cat = e.target.value as Category;
                                const nextSub = SUB_CATEGORIES[cat].includes(
                                  d.sub_category
                                )
                                  ? d.sub_category
                                  : SUB_CATEGORIES[cat][0];
                                updateItem(item.item_code, {
                                  category: cat,
                                  sub_category: nextSub,
                                });
                              }}
                              className="rounded border border-slate-300 px-2 py-1 text-xs"
                            >
                              <option value="RM">RM</option>
                              <option value="PM">PM</option>
                            </select>
                          </td>
                          <td className="px-3 py-2">
                            <select
                              value={d.sub_category}
                              onChange={(e) =>
                                updateItem(item.item_code, {
                                  sub_category: e.target.value,
                                })
                              }
                              className="rounded border border-slate-300 px-2 py-1 text-xs"
                            >
                              {subs.map((s) => (
                                <option key={s} value={s}>
                                  {s}
                                </option>
                              ))}
                            </select>
                          </td>
                          <td className="px-3 py-2 text-xs text-slate-500">
                            <span className="font-medium">
                              {item.suggestion.confidence}
                            </span>{" "}
                            — {item.suggestion.reason}
                          </td>
                        </tr>
                      );
                    })}
                    {preview.unseen_items.length === 0 && (
                      <tr>
                        <td
                          colSpan={6}
                          className="px-3 py-8 text-center text-sm text-slate-500"
                        >
                          No unseen items in the uploaded files.
                        </td>
                      </tr>
                    )}
                  </tbody>
                </table>
              </div>
            </section>
          </>
        )}
      </div>
    </main>
  );
}
