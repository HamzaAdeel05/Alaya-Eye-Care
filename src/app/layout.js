import "./globals.css";

export const metadata = {
  title: "Alaya Eye Care | Dr. Arslan Patient Report Generator",
  description: "A focused patient examination report generator for Dr. Arslan at Alaya Eye Care.",
  icons: {
    icon: [{ url: "/alaya-eye-care-logo.png", type: "image/png", sizes: "1600x1540" }],
    apple: [{ url: "/alaya-eye-care-logo.png", type: "image/png", sizes: "1600x1540" }],
  },
};

export default function RootLayout({ children }) {
  return (
    <html lang="en">
      <body className="app-body">{children}</body>
    </html>
  );
}
