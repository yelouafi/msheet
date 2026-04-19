import { configDefaults, defineConfig } from "vitest/config";
import react from "@vitejs/plugin-react";
import tailwindcss from "@tailwindcss/vite";

export default defineConfig({
  plugins: [react(), tailwindcss()],
  server: {
    port: 5180,
  },
  test: {
    exclude: [...configDefaults.exclude, "tests/webview/**", ".claude/worktrees/**"],
  },
});
