/**
 * Preloaded by `bun test` (see bunfig.toml): points the data directory at a throwaway folder before any test
 * imports the server. Without it, tests that do not set HUB_DATA_DIR themselves write into the real .local
 * (e.g. a mocked Microsoft login overwrote the signed-in user's tokens.json).
 */
import { mkdtempSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";

process.env.HUB_DATA_DIR = mkdtempSync(join(tmpdir(), "assistant-test-data-"));
