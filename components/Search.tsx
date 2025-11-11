"use client";

import React from "react";
import { chapters } from "@content/chapters";
import Link from "next/link";

export default function Search() {
  const [query, setQuery] = React.useState("");
  const normalized = query.trim().toLowerCase();
  const filtered = normalized
    ? chapters.filter(
        (c) =>
          c.title.toLowerCase().includes(normalized) ||
          c.summary.toLowerCase().includes(normalized) ||
          c.content.toLowerCase().includes(normalized)
      )
    : [];

  return (
    <div>
      <div className="search">
        <input
          value={query}
          onChange={(e) => setQuery(e.target.value)}
          placeholder="Search chapters and content..."
          aria-label="Search"
        />
      </div>
      {normalized && (
        <div className="card" style={{ marginBottom: 24 }}>
          <strong>Results</strong>
          <ul>
            {filtered.length === 0 && <li>No results</li>}
            {filtered.slice(0, 8).map((c) => (
              <li key={c.slug} style={{ margin: "8px 0" }}>
                <Link href={`/chapters/${c.slug}`}>{c.title}</Link>
              </li>
            ))}
          </ul>
        </div>
      )}
    </div>
  );
}
