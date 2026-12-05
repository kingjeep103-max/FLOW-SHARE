import type { CloudflareConfig } from "cf/config";

export default {
  worker: {
    "name": "flow-share",
    "compatibilityDate": "2026-12-05",
    "observability": {
      "enabled": true,
      "traces": {
        "enabled": true
      }
    },
    "assets": {
      "notFoundHandling": "single-page-application"
    }
  }
} satisfies CloudflareConfig;
