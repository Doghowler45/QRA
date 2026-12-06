import { createRoot } from "react-dom/client";
import "../ui/base.css";
import "../ui/components.css";
import "./qra.css";
import { applyTheme, initialTheme } from "../ui/theme";
import { QraApp } from "./QraApp";

// ?theme=dark or ?theme=light overrides the saved choice (for checking the page).
const forced = new URLSearchParams(location.search).get("theme");
applyTheme(forced === "dark" || forced === "light" ? forced : initialTheme());

createRoot(document.getElementById("root")!).render(<QraApp />);
