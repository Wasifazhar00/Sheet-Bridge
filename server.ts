import http from "http";
import express from "express";
import path from "path";
import fs from "fs";
import dotenv from "dotenv";
import { GoogleGenAI } from "@google/genai";

dotenv.config();

const app = express();
const PORT = Number(process.env.PORT) || 3000;
const isProd = process.env.NODE_ENV === "production";

app.use(express.json());

// Shared server-side Gemini client using Interactions API
const ai = new GoogleGenAI({
  apiKey: process.env.GEMINI_API_KEY,
  httpOptions: { headers: { "User-Agent": "aistudio-build" } },
});

interface CitationSource {
  url: string;
  title?: string;
}

// Health check
app.get("/api/health", (_req, res) => {
  res.json({ ok: true });
});

// Optional Google Search Grounding lookup for verifying tax rates, HS codes,
// currencies, vendors, or compliance data extracted from PDFs.
app.post("/api/search-lookup", async (req, res) => {
  try {
    const rawQuery = typeof req.body?.query === "string" ? req.body.query.trim() : "";
    const contextHint =
      typeof req.body?.context === "string" ? req.body.context.trim().slice(0, 600) : "";

    if (!rawQuery) {
      res.status(400).json({ error: "Please enter a lookup query." });
      return;
    }

    if (rawQuery.length > 500) {
      res.status(400).json({ error: "Query must be 500 characters or fewer." });
      return;
    }

    if (!process.env.GEMINI_API_KEY) {
      res.status(503).json({
        error:
          "Online lookup is not configured on this server. Offline PDF extraction and Excel export remain fully available.",
      });
      return;
    }

    const prompt = contextHint
      ? `Lookup request: ${rawQuery}\n\nRelevant extracted PDF context:\n${contextHint}`
      : rawQuery;

    const interaction = await ai.interactions.create({
      model: "gemini-helium",
      input: prompt,
      system_instruction:
        "You are a concise reference lookup assistant for business document processing (invoices, purchase orders, packing lists, tax/VAT rates, HS tariff codes, currency rates, vendor verification). Answer accurately using current Google Search results. Keep answers structured, concise, and practical with bullet points for key figures, codes, or dates. State clearly if information varies by region or could not be confirmed.",
      tools: [{ type: "google_search" }],
      store: false,
    });

    const answer = interaction.output_text?.trim() || "No grounded answer was returned.";

    // Extract deduplicated url_citation sources from model_output steps
    const sourceMap = new Map<string, CitationSource>();
    for (const step of interaction.steps ?? []) {
      if (step.type === "model_output") {
        for (const block of step.content ?? []) {
          if (block.type === "text") {
            for (const ann of block.annotations ?? []) {
              if (ann.type === "url_citation" && ann.url && !sourceMap.has(ann.url)) {
                sourceMap.set(ann.url, {
                  url: ann.url,
                  title: ann.title || undefined,
                });
              }
            }
          }
        }
      }
    }

    res.json({
      answer,
      sources: Array.from(sourceMap.values()),
    });
  } catch (err: unknown) {
    const message =
      err instanceof Error ? err.message : "Failed to complete online search lookup.";
    const status =
      message.includes("API_KEY_INVALID") || message.includes("PERMISSION_DENIED")
        ? 403
        : message.includes("RESOURCE_EXHAUSTED") || message.includes("429")
        ? 429
        : 500;
    console.error("Search lookup error:", message);
    res.status(status).json({ error: message });
  }
});

async function startServer() {
  const httpServer = http.createServer(app);

  if (!isProd) {
    const { createServer: createViteServer } = await import("vite");
    const vite = await createViteServer({
      server: {
        middlewareMode: true,
        hmr: process.env.DISABLE_HMR === "true" ? false : { server: httpServer },
      },
      appType: "spa",
    });
    app.use(vite.middlewares);
  } else {
    const distDir = path.resolve(process.cwd(), "dist");
    app.use(express.static(distDir));
    app.get("*", (_req, res) => {
      const indexFile = path.join(distDir, "index.html");
      if (fs.existsSync(indexFile)) {
        res.sendFile(indexFile);
      } else {
        res.status(404).send("Build not found. Run npm run build first.");
      }
    });
  }

  httpServer.listen(PORT, "0.0.0.0", () => {
    console.log(`SheetBridge server running on http://localhost:${PORT}`);
  });
}

startServer();
