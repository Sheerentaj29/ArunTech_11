// GET /api/health — operational database health check (no secrets).
// Reports which SQLite file the server resolved, whether the process can
// read/write it (SQLite needs write access to its DIRECTORY for journal
// files too), and whether a real query succeeds. Used to diagnose
// "database error" 503/500 responses in deployed environments.
//
// Everything here is defensive: the Prisma client module is imported
// dynamically inside try/catch so that even a module-scope failure is
// reported as JSON instead of a bare 500.
import { NextResponse } from "next/server";
import { existsSync, accessSync, constants as fsConstants, readdirSync, statSync } from "node:fs";
import { dirname, join } from "node:path";

function checkWritable(path: string): boolean {
  try {
    accessSync(path, fsConstants.W_OK);
    return true;
  } catch {
    return false;
  }
}

export async function GET() {
  const rawUrl = process.env.DATABASE_URL ?? "";
  const dbPath = rawUrl.replace(/^file:/, "").replace(/\?.*$/, "");
  const boot =
    (globalThis as unknown as {
      __dbBootCheck?: { ok: boolean; ms: number; error: string | null }
    }).__dbBootCheck ?? null;

  let userCount: number | null = null;
  let queryError: string | null = null;
  let importError: string | null = null;
  let databaseHealthy: boolean | null = null;

  // Inspect the Prisma runtime files exactly as this process sees them.
  function inspectDir(dir: string): unknown {
    try {
      return readdirSync(dir).map((f) => {
        try {
          const st = statSync(join(dir, f));
          return `${f} (${st.size}B${st.isSymbolicLink() ? ", symlink" : ""})`;
        } catch {
          return `${f} (stat failed)`;
        }
      });
    } catch (e) {
      return `readdir failed: ${e instanceof Error ? e.message : String(e)}`;
    }
  }
  const prismaRuntime = {
    runtimeDir: inspectDir("/app/node_modules/@prisma/client/runtime"),
    prismaClientDir: inspectDir("/app/node_modules/.prisma/client"),
    resolveLibraryJs: (() => {
      try {
        return require.resolve("@prisma/client/runtime/library.js");
      } catch (e) {
        return `resolve failed: ${e instanceof Error ? (e as NodeJS.ErrnoException).message : String(e)}`;
      }
    })(),
  };

  try {
    const mod = await import("@/lib/db");
    databaseHealthy = mod.databaseHealthy;
    try {
      userCount = await mod.db.user.count();
    } catch (e) {
      queryError = e instanceof Error ? `${e.name}: ${e.message}` : String(e);
    }
  } catch (e) {
    importError = e instanceof Error ? `${e.name}: ${e.message}` : String(e);
  }

  return NextResponse.json({
    ok: queryError === null && importError === null,
    node: process.version,
    cwd: process.cwd(),
    workspaceRoot: process.env.WORKSPACE_ROOT ?? null,
    dbUrl: rawUrl,
    dbPath,
    dbExists: dbPath ? existsSync(dbPath) : false,
    dbWritable: dbPath ? checkWritable(dbPath) : false,
    dbDirWritable: dbPath ? checkWritable(dirname(dbPath)) : false,
    databaseHealthy,
    bootCheck: boot,
    prismaRuntime,
    userCount,
    queryError: queryError ? queryError.slice(0, 800) : null,
    importError: importError ? importError.slice(0, 800) : null,
  });
}
