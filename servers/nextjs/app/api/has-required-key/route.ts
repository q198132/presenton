import { NextResponse } from "next/server";
import fs from "fs";

export const dynamic = "force-dynamic";

export async function GET() {
  const userConfigPath = process.env.USER_CONFIG_PATH;

  let keyFromFile = "";
  let modelFromFile = "";
  let providerFromFile = "";
  if (userConfigPath && fs.existsSync(userConfigPath)) {
    try {
      const raw = fs.readFileSync(userConfigPath, "utf-8");
      const cfg = JSON.parse(raw || "{}");
      keyFromFile =
        cfg?.CUSTOM_LLM_API_KEY || cfg?.LLM_API_KEY || cfg?.OPENAI_API_KEY || "";
      modelFromFile = cfg?.CUSTOM_MODEL || cfg?.LLM_MODEL_NAME || "";
      providerFromFile =
        cfg?.CUSTOM_LLM_URL || cfg?.LLM_BASE_URL ? "custom" : "";
    } catch { }
  }

  const keyFromEnv =
    process.env.CUSTOM_LLM_API_KEY ||
    process.env.LLM_API_KEY ||
    process.env.OPENAI_API_KEY ||
    "";
  const modelFromEnv = process.env.CUSTOM_MODEL || process.env.LLM_MODEL_NAME || "";
  const hasKey = Boolean((keyFromFile || keyFromEnv).trim());

  return NextResponse.json({
    hasKey,
    model: modelFromFile || modelFromEnv || "qwen3.6-plus",
    provider:
      providerFromFile ||
      (process.env.CUSTOM_LLM_URL || process.env.LLM_BASE_URL ? "custom" : "openai")
  });
}
