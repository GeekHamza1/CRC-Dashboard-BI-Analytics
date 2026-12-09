"use client";

import dynamic from "next/dynamic";
import { Footer } from "@/components/footer";
import { LoadingOverlay } from "@/components/loading-overlay";

const SatisfactionDashboard = dynamic(
  () => import("@/components/satisfaction/satisfaction-dashboard"),
  {
    ssr: false,
    loading: () => <LoadingOverlay label="Chargement des statistiques…" />,
  },
);

export default function SatisfactionPage() {
  return (
    <>
      <main className="flex-grow">
        <SatisfactionDashboard />
      </main>
      <Footer />
    </>
  );
}
