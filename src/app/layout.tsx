import type { Metadata } from "next";
import "./globals.css";

export const metadata: Metadata = {
  title: "Sign in — CampnAI",
  description: "Sign in or create your CampnAI account.",
};

export default function RootLayout({
  children,
}: Readonly<{
  children: React.ReactNode;
}>) {
  return (
    <html lang="en">
      <body>{children}</body>
    </html>
  );
}
