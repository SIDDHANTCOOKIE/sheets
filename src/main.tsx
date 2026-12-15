import "./styles.css";
import { initStorage } from "./lib/storage/kv";

// The desktop app loads what this device stores from its files first: the signer reads its accounts as soon as
// its module loads, so the app is imported only after that (on the website initStorage returns at once).
async function start(): Promise<void> {
  try {
    await initStorage();
  } catch (error) {
    // Desktop only (the website never fails here). Starting anyway would keep accounts in the web view
    // instead of the app's files, so say what happened instead.
    console.error("Could not open this device's storage.", error);
    const root = document.getElementById("root")!;
    root.innerHTML = "";
    const box = document.createElement("div");
    box.className = "splash";
    box.textContent = `Formstr Sheets couldn't open the files it keeps on this computer: ${
      error instanceof Error ? error.message : String(error)
    }. Close the app and open it again.`;
    root.appendChild(box);
    return;
  }
  const [{ createRoot }, { default: App }, { bootstrapLocalRelay }] = await Promise.all([
    import("react-dom/client"),
    import("./App"),
    import("./lib/localRelay"),
  ]);
  bootstrapLocalRelay();
  createRoot(document.getElementById("root")!).render(<App />);
}

void start();
