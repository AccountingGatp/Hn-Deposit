import "./globals.css";

export const metadata = {
  title: "Remote Deposit Check Extractor",
  description: "Extract check line items from scanned remote-deposit PDF batches.",
};

export default function RootLayout({ children }) {
  return (
    <html lang="en">
      <body>{children}</body>
    </html>
  );
}
