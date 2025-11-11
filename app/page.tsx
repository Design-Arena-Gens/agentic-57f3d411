import Link from "next/link";
import { chapters } from "@content/chapters";
import Search from "@components/Search";

export default function Page() {
  return (
    <div>
      <h1>VBA eBook</h1>
      <p className="prose" style={{ color: "#475569" }}>
        Learn Visual Basic for Applications (VBA) with concise explanations and real-world examples.
      </p>
      <Search />
      <section className="toc">
        {chapters.map((c) => (
          <article key={c.slug} className="card">
            <Link href={`/chapters/${c.slug}`}>
              <h3>{c.title}</h3>
              <p>{c.summary}</p>
            </Link>
          </article>
        ))}
      </section>
    </div>
  );
}
