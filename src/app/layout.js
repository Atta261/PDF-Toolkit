import "./globals.css";
import { Analytics } from '@vercel/analytics/next';

export const metadata = {
  title: "PDF Toolkit V3",
  description: "Browser-based PDF tools built with Next.js and React.",
};

export default function RootLayout({ children }) {
  return (
    <html lang="en">
      <body>
        {children}
        <Analytics />
      </body>
    </html>
  );
}
