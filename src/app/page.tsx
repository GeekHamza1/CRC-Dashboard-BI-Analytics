"use client";

import dynamic from "next/dynamic";
import { Footer } from "@/components/footer";
import { LoadingOverlay } from "@/components/loading-overlay";

const CrcDashboard = dynamic(
  () => import("@/components/crc/crc-dashboard"),
  {
    ssr: false,
    loading: () => <LoadingOverlay label="Chargement du dashboard CRC…" />,
  }
);

export default function HomePage() {
  return (
    <>
      <main className="flex-grow">
        <CrcDashboard />
      </main>
      <Footer />
    </>
  );
}