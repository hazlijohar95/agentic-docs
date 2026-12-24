import { setWasmSource } from "@extend-ai/react-xlsx";
import { createRoot } from "react-dom/client";
import { App } from "./App.tsx";
import engineUrl from "./engine/duke_sheets.wasm?url";
import "./styles.css";

// Our build of the engine in place of the one the package ships. Workers load it too, so the address has to be absolute.
setWasmSource(new URL(engineUrl, location.href).href);

createRoot(document.getElementById("root")!).render(<App />);
