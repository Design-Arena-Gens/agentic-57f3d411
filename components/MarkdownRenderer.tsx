"use client";

import React from "react";
import ReactMarkdown from "react-markdown";
import rehypeHighlight from "rehype-highlight";

type Props = {
  markdown: string;
};

export default function MarkdownRenderer({ markdown }: Props) {
  return (
    <ReactMarkdown rehypePlugins={[rehypeHighlight]}>{markdown}</ReactMarkdown>
  );
}
