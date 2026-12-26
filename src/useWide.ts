import { useSyncExternalStore } from "react";

/** Two files need this much room to stand side by side. */
const query = window.matchMedia("(min-width: 1080px)");

const subscribe = (onChange: () => void) => {
  query.addEventListener("change", onChange);
  return () => query.removeEventListener("change", onChange);
};

export const useWide = () => useSyncExternalStore(subscribe, () => query.matches);
