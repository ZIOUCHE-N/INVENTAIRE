import Link from "next/link";
import { DashboardMovementReport } from "@/components/DashboardMovementReport";

export const dynamic = "force-dynamic";

export default async function HomePage() {
  return (
    <main className="flex min-h-screen flex-col items-center justify-between p-8">
      <h1 className="text-2xl font-bold text-slate-900">Parc Unitaire, Codification & Codes-Barres</h1>
      <nav className="flex gap-2 mb-6">
        <Link href="/login">Login</Link>
        <Link href="/desktop">Dashboard</Link>
      </nav>
    </main>
  );
}
