import type { Metadata } from "next";

export const metadata: Metadata = {
  title: "JPG-PDF to Excel",
  description: "Extract tables from PDFs and images into formatted Excel workbooks.",
};

export default function RootLayout({
  children,
}: Readonly<{
  children: React.ReactNode;
}>) {
  return (
    <html lang="en">
      <body style={{ margin: 0, fontFamily: "system-ui, sans-serif", background: "#1e1e1e", color: "#cccccc" }}>
        {children}
      </body>
    </html>
  );
}
