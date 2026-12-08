import { defineConfig } from "vite";
import react from "@vitejs/plugin-react";
import { execFile } from "node:child_process";
import { mkdtemp, writeFile, readFile, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";

const QPDF_BIN = "C:\\Program Files\\qpdf\\bin\\qpdf.exe";

function qpdfProtectPlugin() {
  return {
    name: "flex-qpdf-protect",
    configureServer(server) {
      server.middlewares.use("/api/protect-pdf", async (req, res) => {
        if (req.method !== "POST") {
          res.statusCode = 405;
          res.end("Method Not Allowed");
          return;
        }
        let tmpDir = "";
        try {
          const chunks = [];
          for await (const chunk of req) chunks.push(chunk);
          const body = Buffer.concat(chunks);

          const rawPw = req.headers["x-pdf-password"] || "";
          const password = decodeURIComponent(String(rawPw));
          if (!password || password.length < 4) {
            res.statusCode = 400;
            res.end("Password must be at least 4 characters long.");
            return;
          }
          if (!body.length || body.subarray(0, 4).toString("ascii") !== "%PDF") {
            res.statusCode = 400;
            res.end("Invalid PDF file.");
            return;
          }

          tmpDir = await mkdtemp(join(tmpdir(), "flex-qpdf-"));
          const inPdf = join(tmpDir, "input.pdf");
          const outPdf = join(tmpDir, "protected.pdf");
          await writeFile(inPdf, body);

          await new Promise((resolve, reject) => {
            execFile(
              QPDF_BIN,
              ["--encrypt", password, password, "256", "--", inPdf, outPdf],
              { windowsHide: true },
              (err, _stdout, stderr) => {
                if (err) reject(new Error(stderr || err.message || "qpdf encryption failed"));
                else resolve();
              }
            );
          });

          const encrypted = await readFile(outPdf);
          res.statusCode = 200;
          res.setHeader("Content-Type", "application/pdf");
          res.setHeader("Cache-Control", "no-store");
          res.end(encrypted);
        } catch (err) {
          res.statusCode = 500;
          res.end(err?.message || "Failed to encrypt PDF.");
        } finally {
          if (tmpDir) await rm(tmpDir, { recursive: true, force: true }).catch(() => {});
        }
      });
    }
  };
}

export default defineConfig({
  plugins: [react(), qpdfProtectPlugin()],
  server: { port: 5173 }
});
