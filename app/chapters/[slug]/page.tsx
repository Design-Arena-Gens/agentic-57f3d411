import { notFound } from "next/navigation";
import Link from "next/link";
import { chapters } from "@content/chapters";
import MarkdownRenderer from "@components/MarkdownRenderer";

export function generateStaticParams() {
  return chapters.map((c) => ({ slug: c.slug }));
}

export function generateMetadata({ params }: { params: { slug: string } }) {
  const chapter = chapters.find((c) => c.slug === params.slug);
  if (!chapter) return {};
  return { title: `${chapter.title} ? VBA eBook`, description: chapter.summary };
}

export default function ChapterPage({ params }: { params: { slug: string } }) {
  const chapter = chapters.find((c) => c.slug === params.slug);
  if (!chapter) return notFound();

  const currentIndex = chapters.findIndex((c) => c.slug === chapter.slug);
  const prev = chapters[currentIndex - 1];
  const next = chapters[currentIndex + 1];

  return (
    <article>
      <p style={{ marginBottom: 8 }}>
        <Link href="/">? Back to Table of Contents</Link>
      </p>
      <h1>{chapter.title}</h1>
      <p style={{ color: "#475569", marginTop: 0 }}>{chapter.summary}</p>
      <div className="prose">
        <MarkdownRenderer markdown={chapter.content} />
      </div>
      <hr style={{ margin: "32px 0", borderColor: "#e2e8f0" }} />
      <nav style={{ display: "flex", justifyContent: "space-between" }}>
        <span>
          {prev ? (
            <Link href={`/chapters/${prev.slug}`}>? {prev.title}</Link>
          ) : (
            <span />
          )}
        </span>
        <span>
          {next ? (
            <Link href={`/chapters/${next.slug}`}>{next.title} ?</Link>
          ) : (
            <span />
          )}
        </span>
      </nav>
    </article>
  );
}
