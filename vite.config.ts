import { resolve } from "node:path";
import { defineConfig } from "vite";

/** Static pages for GitHub Pages (`/xbpm-mail/`): the task pane and the sign in dialog. */
export default defineConfig({
  base: "./",
  root: "src",
  publicDir: resolve("public"),
  build: {
    outDir: resolve("dist"),
    emptyOutDir: true,
    rollupOptions: {
      input: { taskpane: resolve("src/taskpane/index.html"), auth: resolve("src/auth/auth.html") },
    },
  },
  test: { environment: "jsdom", testTimeout: 10_000 },
});
