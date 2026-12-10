
import { defineConfig } from "vite";

import { cloudflare } from "@cloudflare/vite-plugin";

export default defineConfig({
  resolve: {
    // app.js mounts an in-DOM template (index.html), which needs Vue's
    // runtime+compiler build — the default "vue" alias is runtime-only.
    alias: {
      vue: "vue/dist/vue.esm-bundler.js",
    },
  },
  plugins: [cloudflare()],
  define: {
    __VUE_OPTIONS_API__: true,
    __VUE_PROD_DEVTOOLS__: false,
    __VUE_PROD_HYDRATION_MISMATCH_DETAILS__: false,
  },
});
