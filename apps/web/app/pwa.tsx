"use client";

/** Registers the service worker and shows an install button only when
 * the browser actually offers installation (beforeinstallprompt). */
import { useEffect, useState } from "react";
import { Download } from "lucide-react";

interface InstallEvent extends Event {
  prompt: () => Promise<void>;
  userChoice: Promise<{ outcome: string }>;
}

export default function PwaInstall() {
  const [installEvent, setInstallEvent] = useState<InstallEvent | null>(null);

  useEffect(() => {
    if ("serviceWorker" in navigator) {
      navigator.serviceWorker.register("/sw.js").catch(() => {
        /* offline shell is a bonus; the app works without it */
      });
    }
    const handler = (event: Event) => {
      event.preventDefault();
      setInstallEvent(event as InstallEvent);
    };
    window.addEventListener("beforeinstallprompt", handler);
    return () => window.removeEventListener("beforeinstallprompt", handler);
  }, []);

  if (!installEvent) return null;
  return (
    <button
      className="btn-primary fixed bottom-5 left-5 z-50 flex items-center gap-2 px-4 py-2.5 text-sm shadow-xl"
      onClick={async () => {
        await installEvent.prompt();
        const choice = await installEvent.userChoice;
        if (choice.outcome === "accepted") setInstallEvent(null);
      }}
    >
      <Download size={16} /> تثبيت التطبيق على الجهاز
    </button>
  );
}
