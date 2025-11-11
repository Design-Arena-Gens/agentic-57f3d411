import React from "react";
import "highlight.js/styles/github.css";
import "./globals.css";
import type { Metadata } from "next";
import Link from "next/link";

export const metadata: Metadata = {
  title: "VBA eBook",
  description: "A concise, practical eBook for mastering VBA.",
};

export default function RootLayout({
  children,
}: {
  children: React.ReactNode;
}) {
  return (
    <html lang="en">
      <body>
        <header className="site-header">
          <div className="container">
            <Link href="/" className="brand">VBA eBook</Link>
            <nav className="nav">
              <Link href="/">Table of Contents</Link>
            </nav>
          </div>
        </header>
        <main className="container main-content">{children}</main>
        <footer className="site-footer">
          <div className="container">? {new Date().getFullYear()} VBA eBook</div>
        </footer>
      </body>
    </html>
  );
}
