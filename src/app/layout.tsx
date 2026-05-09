import type { Metadata } from 'next';
import './globals.css';

export const metadata: Metadata = {
  title: 'Order Lookup — Find Missing Orders',
  description: 'Upload two Excel sheets and instantly find missing, deduplicated orders.',
};

export default function RootLayout({ children }: { children: React.ReactNode }) {
  return (
    <html lang="en">
      <body>{children}</body>
    </html>
  );
}
