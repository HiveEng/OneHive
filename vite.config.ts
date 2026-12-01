import { defineConfig } from "vite";

// Tauri expects a fixed port and no clearing of its console output (same as HDS).
export default defineConfig({
  clearScreen: false,
  server: { port: 1420, strictPort: true },
  build: { target: "es2022" },
});
