import type { Metadata } from 'next'
import './globals.css'

export const metadata: Metadata = {
  title: 'Excel 累加计算器',
  description: 'Excel 累加计算工具',
}

export default function RootLayout({
  children,
}: {
  children: React.ReactNode
}) {
  return (
    <html lang="zh-CN" suppressHydrationWarning>
      <head>
        <link rel="icon" type="image/svg+xml" href="data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 100 100'%3E%3Cdefs%3E%3ClinearGradient id='g' x1='0%25' y1='0%25' x2='100%25' y2='100%25'%3E%3Cstop offset='0%25' style='stop-color:%2310b981'/%3E%3Cstop offset='100%25' style='stop-color:%2314b8a6'/%3E%3C/linearGradient%3E%3C/defs%3E%3Crect width='100' height='100' rx='20' fill='url(%23g)'/%3E%3Cpath d='M30 35h15v30h-15zM52.5 25h15v40h-15z' fill='white' opacity='0.9'/%3E%3Cpath d='M30 70l15-5 15 5 15-10' stroke='white' stroke-width='3' fill='none' stroke-linecap='round'/%3E%3C/svg%3E" />
      </head>
      <body suppressHydrationWarning>{children}</body>
    </html>
  )
}
