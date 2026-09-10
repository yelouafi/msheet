// Explicit differential-test oracle. Never part of the production entry.
import {createRoot} from "react-dom/client";
import {Spreadsheet} from "../../../src/ui/Spreadsheet";
import "../../../src/index.css";
createRoot(document.getElementById("root")!).render(<Spreadsheet />);
