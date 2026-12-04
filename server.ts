import express from "express";
import path from "path";
import dotenv from "dotenv";
import { createServer as createViteServer } from "vite";
import { GoogleGenAI, Type } from "@google/genai";

dotenv.config();

const ai = new GoogleGenAI({
  apiKey: process.env.GEMINI_API_KEY,
  httpOptions: {
    headers: {
      'User-Agent': 'aistudio-build',
    }
  }
});

// Helper for fallback fuzzy matching when GenAI fails or is rate-limited
function findFallbackSemanticMatch(target: string, goldenList: string[]): string | null {
  const clean = (s: string) => s.toLowerCase().trim().replace(/[\s-_()/]+/g, " ");
  const cleanTarget = clean(target);
  if (!cleanTarget) return null;

  // Split into words
  const targetWords = cleanTarget.split(" ").filter(w => w.length > 1);

  let bestMatch: string | null = null;
  let highestScore = 0;

  for (const golden of goldenList) {
    const cleanGolden = clean(golden);
    if (!cleanGolden) continue;

    // Direct substring checks
    if (cleanGolden.includes(cleanTarget) || cleanTarget.includes(cleanGolden)) {
      const score = Math.min(cleanTarget.length, cleanGolden.length) / Math.max(cleanTarget.length, cleanGolden.length);
      if (score > highestScore) {
        highestScore = score + 0.5; // Bonus for substring match
        bestMatch = golden;
      }
    }

    // Word overlap check
    const goldenWords = cleanGolden.split(" ").filter(w => w.length > 1);
    if (targetWords.length > 0 && goldenWords.length > 0) {
      const intersection = targetWords.filter(w => goldenWords.includes(w));
      const overlapScore = intersection.length / Math.max(targetWords.length, goldenWords.length);
      if (overlapScore > highestScore && overlapScore >= 0.3) {
        highestScore = overlapScore;
        bestMatch = golden;
      }
    }

    // Character-level bigram Jaccard similarity as fallback
    const getBigrams = (str: string) => {
      const bigrams = new Set<string>();
      for (let i = 0; i < str.length - 1; i++) {
        bigrams.add(str.substring(i, i + 2));
      }
      return bigrams;
    };

    const targetBigrams = getBigrams(cleanTarget);
    const goldenBigrams = getBigrams(cleanGolden);
    if (targetBigrams.size > 0 && goldenBigrams.size > 0) {
      const unionSize = new Set([...targetBigrams, ...goldenBigrams]).size;
      const intersectionSize = [...targetBigrams].filter(b => goldenBigrams.has(b)).length;
      const jaccard = intersectionSize / unionSize;
      if (jaccard > highestScore && jaccard > 0.25) {
        highestScore = jaccard;
        bestMatch = golden;
      }
    }
  }

  // Only return if we have a reasonably confident match
  return highestScore >= 0.25 ? bestMatch : null;
}

async function startServer() {
  const app = express();
  const PORT = 3000;

  app.use(express.json({ limit: "50mb" }));

  // Helper to validate API keys (ignoring empty or placeholder values)
  const isValidKey = (val?: string) =>
    Boolean(
      val &&
      val.trim() !== "" &&
      val !== "undefined" &&
      val !== "null" &&
      !val.startsWith("MY_")
    );

  // Helper to strip optional markdown code fences before JSON.parse
  const parseJsonResponse = (raw: string) => {
    const cleaned = raw
      .trim()
      .replace(/^```(?:json)?\s*/i, "")
      .replace(/\s*```$/i, "")
      .trim();
    return JSON.parse(cleaned || "{}") as {
      mappings?: Array<{ target: string; golden: string }>;
    };
  };

  // API endpoint to verify whether the selected AI engine's API key is valid and connected
  app.post("/api/verify-engine", async (req, res) => {
    try {
      const { engine = "gemini" } = req.body as {
        engine?: "gemini" | "openai" | "claude" | "local";
      };

      if (engine === "local") {
        res.json({
          ok: true,
          engine,
          status: "local",
          source: "local",
          message: "本地模糊比對模式就緒（無需 API Key）",
        });
        return;
      }

      const timeoutMs = 8000;

      if (engine === "openai") {
        const openaiKey = process.env.OPENAI_API_KEY;
        if (!isValidKey(openaiKey)) {
          res.json({
            ok: false,
            engine,
            status: "missing_key",
            source: "server",
            message: "未設定 OPENAI_API_KEY，無法連接 ChatGPT",
          });
          return;
        }

        try {
          const modelId = process.env.OPENAI_MODEL || "gpt-4o-mini";
          const apiRes = await fetch(`https://api.openai.com/v1/models/${encodeURIComponent(modelId)}`, {
            method: "GET",
            headers: { Authorization: `Bearer ${openaiKey}` },
            signal: AbortSignal.timeout(timeoutMs),
          });

          if (apiRes.ok) {
            res.json({
              ok: true,
              engine,
              status: "connected",
              source: "server",
              message: `已正確使用 OPENAI_API_KEY 連接 ChatGPT (${modelId})`,
            });
          } else if (apiRes.status === 401 || apiRes.status === 403) {
            res.json({
              ok: false,
              engine,
              status: "invalid_key",
              source: "server",
              message: `OPENAI_API_KEY 無效或權限不足 (HTTP ${apiRes.status})`,
            });
          } else {
            res.json({
              ok: false,
              engine,
              status: "error",
              source: "server",
              message: `ChatGPT API 連線異常 (HTTP ${apiRes.status})`,
            });
          }
        } catch (err: any) {
          res.json({
            ok: false,
            engine,
            status: "error",
            source: "server",
            message: `無法連線至 OpenAI 伺服器：${err?.message || "網路或逾時錯誤"}`,
          });
        }
        return;
      }

      if (engine === "claude") {
        const anthropicKey = process.env.ANTHROPIC_API_KEY;
        if (!isValidKey(anthropicKey)) {
          res.json({
            ok: false,
            engine,
            status: "missing_key",
            source: "server",
            message: "未設定 ANTHROPIC_API_KEY，無法連接 Claude",
          });
          return;
        }

        try {
          const apiRes = await fetch("https://api.anthropic.com/v1/models?limit=1", {
            method: "GET",
            headers: {
              "x-api-key": anthropicKey!,
              "anthropic-version": "2023-06-01",
            },
            signal: AbortSignal.timeout(timeoutMs),
          });

          if (apiRes.ok) {
            res.json({
              ok: true,
              engine,
              status: "connected",
              source: "server",
              message: "已正確使用 ANTHROPIC_API_KEY 連接 Claude",
            });
          } else if (apiRes.status === 401 || apiRes.status === 403) {
            res.json({
              ok: false,
              engine,
              status: "invalid_key",
              source: "server",
              message: `ANTHROPIC_API_KEY 無效或權限不足 (HTTP ${apiRes.status})`,
            });
          } else {
            res.json({
              ok: false,
              engine,
              status: "error",
              source: "server",
              message: `Claude API 連線異常 (HTTP ${apiRes.status})`,
            });
          }
        } catch (err: any) {
          res.json({
            ok: false,
            engine,
            status: "error",
            source: "server",
            message: `無法連線至 Anthropic 伺服器：${err?.message || "網路或逾時錯誤"}`,
          });
        }
        return;
      }

      // Default: Gemini AI
      const geminiKey = process.env.GEMINI_API_KEY;
      if (!isValidKey(geminiKey)) {
        res.json({
          ok: false,
          engine: "gemini",
          status: "missing_key",
          source: "server",
          message: "未設定 GEMINI_API_KEY，無法連接 Gemini AI",
        });
        return;
      }

      try {
        await Promise.race([
          ai.models.get({ model: "gemini-3.5-flash" }),
          new Promise<never>((_, reject) =>
            setTimeout(() => reject(new Error("連線逾時")), timeoutMs)
          ),
        ]);
        res.json({
          ok: true,
          engine: "gemini",
          status: "connected",
          source: "server",
          message: "已正確使用 GEMINI_API_KEY 連接 Gemini AI (gemini-3.5-flash)",
        });
      } catch (err: any) {
        const msg = String(err?.message || err || "");
        const isAuthErr = /401|403|api[ _-]?key|permission|unauthorized|invalid/i.test(msg);
        res.json({
          ok: false,
          engine: "gemini",
          status: isAuthErr ? "invalid_key" : "error",
          source: "server",
          message: isAuthErr
            ? "GEMINI_API_KEY 無效或權限不足，請檢查 Secrets 設定"
            : `Gemini AI 連線驗證失敗：${msg || "無法連線"}`,
        });
      }
    } catch (error) {
      console.error("Verify engine api error:", error);
      res.status(500).json({ error: "Internal Server Error during engine verification." });
    }
  });

  // API endpoint for AI Column Mapping
  app.post("/api/match-columns", async (req, res) => {
    try {
      const { goldenColumns, uploadedColumns, engine = "gemini" } = req.body as {
        goldenColumns: string[];
        uploadedColumns: string[];
        engine?: "gemini" | "openai" | "claude" | "local";
      };

      if (!goldenColumns || !Array.isArray(goldenColumns) || !uploadedColumns || !Array.isArray(uploadedColumns)) {
        res.status(400).json({ error: "Invalid request payload. Must provide goldenColumns and uploadedColumns arrays." });
        return;
      }

      // 1. Direct exact matching
      const normalize = (s: string) => s.trim().toLowerCase().replace(/[\s-_()/]+/g, "");

      const mappings: Array<{
        target: string;
        golden: string | null;
        matchType: "exact" | "ai" | "unmatched";
      }> = [];

      const unmatchedTargets: string[] = [];

      for (const target of uploadedColumns) {
        const normTarget = normalize(target);
        // Find if there's an exact/near-exact match
        const exactMatch = goldenColumns.find(g => normalize(g) === normTarget);

        if (exactMatch) {
          mappings.push({
            target,
            golden: exactMatch,
            matchType: "exact"
          });
        } else {
          unmatchedTargets.push(target);
        }
      }

      // 2. Engine-based matching for those that don't have an exact match
      console.log(`[AI Match] Engine: ${engine} | Total: ${uploadedColumns.length}, exact: ${mappings.length}, unmatched: ${unmatchedTargets.length}`);

      let aiSuccess = true;
      let reason: string | undefined;

      if (unmatchedTargets.length > 0) {
        if (engine === "local") {
          for (const target of unmatchedTargets) {
            const matchedGolden = findFallbackSemanticMatch(target, goldenColumns);
            mappings.push({
              target,
              golden: matchedGolden,
              matchType: matchedGolden ? "ai" : "unmatched"
            });
          }
        } else {
          const prompt = `
You are an Excel spreadsheet column-matching assistant.
We have a master list of "golden" column headers (desired template schema):
${JSON.stringify(goldenColumns)}

We have some uploaded columns that do not have direct exact matches. Find the single closest semantic match for each from our golden list:
${JSON.stringify(unmatchedTargets)}

Rules:
1. Align the uploaded target headers to the golden list of headers.
2. Only match if there is a strong semantic similarity (e.g., "Regulatory Approvals" maps to "Regulatory", "Warranty period" maps to "Warranty", "Sync in" maps to "Sync Input", "Stand" maps to "Foot", "Speaker" maps to "Built-in Speakers").
3. If an uploaded column has absolutely no relation or representation in the golden columns list, map it to empty string "".
          `.trim();

          const callWithRetry = async (fn: () => Promise<{ mappings?: Array<{ target: string; golden: string }> }>) => {
            const retries = 2;
            let delay = 1000;
            for (let attempt = 1; attempt <= retries; attempt++) {
              try {
                const timeoutPromise = new Promise<never>((_, reject) =>
                  setTimeout(() => reject(new Error(`${engine} API call timed out (30s)`)), 30000)
                );
                return await Promise.race([fn(), timeoutPromise]);
              } catch (err: any) {
                console.warn(`[AI Match] ${engine} API call failed (attempt ${attempt}/${retries}):`, err.message || err);
                if (attempt === retries) throw err;
                await new Promise(resolve => setTimeout(resolve, delay));
                delay *= 1.5;
              }
            }
            return {};
          };

          if (engine === "openai") {
            const openaiKey = process.env.OPENAI_API_KEY;
            if (!isValidKey(openaiKey)) {
              console.log("[AI Match] No valid OPENAI_API_KEY configured.");
              aiSuccess = false;
              reason = "missing_api_key";
            } else {
              try {
                const aiResult = await callWithRetry(async () => {
                  const apiRes = await fetch("https://api.openai.com/v1/chat/completions", {
                    method: "POST",
                    headers: {
                      "Content-Type": "application/json",
                      Authorization: `Bearer ${openaiKey}`,
                    },
                    body: JSON.stringify({
                      model: process.env.OPENAI_MODEL || "gpt-4o-mini",
                      temperature: 0,
                      response_format: { type: "json_object" },
                      messages: [
                        {
                          role: "system",
                          content: 'You are an Excel spreadsheet column-matching assistant. Return ONLY a valid JSON object with the exact schema: {"mappings": [{"target": string, "golden": string}]}.'
                        },
                        { role: "user", content: prompt }
                      ]
                    }),
                  });

                  if (!apiRes.ok) {
                    const errBody = await apiRes.text();
                    throw new Error(`OpenAI API error (${apiRes.status}): ${errBody}`);
                  }
                  const data = await apiRes.json() as any;
                  const content = data?.choices?.[0]?.message?.content || "{}";
                  return parseJsonResponse(content);
                });

                if (aiResult.mappings && Array.isArray(aiResult.mappings)) {
                  for (const item of aiResult.mappings) {
                    const matchedGolden = item.golden && item.golden.trim() !== "" && goldenColumns.includes(item.golden) ? item.golden : null;
                    mappings.push({
                      target: item.target,
                      golden: matchedGolden,
                      matchType: matchedGolden ? "ai" : "unmatched"
                    });
                  }
                }
              } catch (aiError) {
                console.error("[AI Match] OpenAI API matching error:", aiError);
                aiSuccess = false;
                reason = "api_error";
              }
            }
          } else if (engine === "claude") {
            const anthropicKey = process.env.ANTHROPIC_API_KEY;
            if (!isValidKey(anthropicKey)) {
              console.log("[AI Match] No valid ANTHROPIC_API_KEY configured.");
              aiSuccess = false;
              reason = "missing_api_key";
            } else {
              try {
                const aiResult = await callWithRetry(async () => {
                  const apiRes = await fetch("https://api.anthropic.com/v1/messages", {
                    method: "POST",
                    headers: {
                      "Content-Type": "application/json",
                      "x-api-key": anthropicKey!,
                      "anthropic-version": "2023-06-01",
                    },
                    body: JSON.stringify({
                      model: process.env.ANTHROPIC_MODEL || "claude-sonnet-4-20250514",
                      max_tokens: 4096,
                      temperature: 0,
                      system: 'You are an Excel spreadsheet column-matching assistant. Return ONLY a valid JSON object with the exact schema: {"mappings": [{"target": string, "golden": string}]}. Do not output markdown fences or extra text.',
                      messages: [
                        { role: "user", content: prompt }
                      ]
                    }),
                  });

                  if (!apiRes.ok) {
                    const errBody = await apiRes.text();
                    throw new Error(`Claude API error (${apiRes.status}): ${errBody}`);
                  }
                  const data = await apiRes.json() as any;
                  const content = data?.content?.[0]?.text || "{}";
                  return parseJsonResponse(content);
                });

                if (aiResult.mappings && Array.isArray(aiResult.mappings)) {
                  for (const item of aiResult.mappings) {
                    const matchedGolden = item.golden && item.golden.trim() !== "" && goldenColumns.includes(item.golden) ? item.golden : null;
                    mappings.push({
                      target: item.target,
                      golden: matchedGolden,
                      matchType: matchedGolden ? "ai" : "unmatched"
                    });
                  }
                }
              } catch (aiError) {
                console.error("[AI Match] Claude API matching error:", aiError);
                aiSuccess = false;
                reason = "api_error";
              }
            }
          } else {
            // Default: Gemini AI
            const hasValidApiKey = isValidKey(process.env.GEMINI_API_KEY);
            if (!hasValidApiKey) {
              console.log("[AI Match] No valid GEMINI_API_KEY configured.");
              aiSuccess = false;
              reason = "missing_api_key";
            } else {
              try {
                const aiResult = await callWithRetry(async () => {
                  console.log("[AI Match] Calling Gemini API...");
                  const response = await ai.models.generateContent({
                    model: "gemini-3.5-flash",
                    contents: prompt,
                    config: {
                      responseMimeType: "application/json",
                      responseSchema: {
                        type: Type.OBJECT,
                        properties: {
                          mappings: {
                            type: Type.ARRAY,
                            description: "List of matched column pairs",
                            items: {
                              type: Type.OBJECT,
                              properties: {
                                target: { type: Type.STRING, description: "The original unmatched target header" },
                                golden: { type: Type.STRING, description: "The semantically matched golden header from the goldenColumns list, or empty string if no reasonable semantic match exists" }
                              },
                              required: ["target", "golden"]
                            }
                          }
                        },
                        required: ["mappings"]
                      }
                    }
                  });
                  return parseJsonResponse(response?.text || "{}");
                });

                if (aiResult.mappings && Array.isArray(aiResult.mappings)) {
                  for (const item of aiResult.mappings) {
                    const matchedGolden = item.golden && item.golden.trim() !== "" && goldenColumns.includes(item.golden) ? item.golden : null;
                    mappings.push({
                      target: item.target,
                      golden: matchedGolden,
                      matchType: matchedGolden ? "ai" : "unmatched"
                    });
                  }
                }
              } catch (aiError) {
                console.error("[AI Match] Gemini API matching error:", aiError);
                aiSuccess = false;
                reason = "api_error";
              }
            }
          }
        }
      }

      // If AI succeeded, make sure all unmatched columns have some entry in mappings
      if (aiSuccess && unmatchedTargets.length > 0) {
        const mappedTargets = new Set(mappings.map(m => m.target));
        const remainingTargets = unmatchedTargets.filter(t => !mappedTargets.has(t));
        for (const target of remainingTargets) {
          mappings.push({
            target,
            golden: null,
            matchType: "unmatched"
          });
        }
      }

      res.json({ mappings, aiSuccess, engine, reason });
    } catch (error) {
      console.error("Match columns api error:", error);
      res.status(500).json({ error: "Internal Server Error during column matching." });
    }
  });

  // Serve static files / Vite middleware
  if (process.env.NODE_ENV !== "production") {
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: "spa",
    });
    app.use(vite.middlewares);
  } else {
    const distPath = path.join(process.cwd(), "dist");
    app.use(express.static(distPath));
    app.get("*", (req, res) => {
      res.sendFile(path.join(distPath, "index.html"));
    });
  }

  app.listen(PORT, "0.0.0.0", () => {
    console.log(`Server running on http://0.0.0.0:${PORT}`);
  });
}

startServer();
