/** drizzle-kit: `bunx drizzle-kit generate` writes server/db/migrations from server/db/schema.ts (embedded in the server). */
import { defineConfig } from "drizzle-kit";

export default defineConfig({ dialect: "sqlite", schema: "./server/db/schema.ts", out: "./server/db/migrations" });
