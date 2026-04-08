/* This script starts the FastAPI and Next.js servers, setting up user configuration if necessary. It reads environment variables to configure API keys and other settings, ensuring that the user configuration file is created if it doesn't exist. The script also handles the starting of both servers and keeps the Node.js process alive until one of the servers exits. */

import { join, dirname } from "path";
import { fileURLToPath } from "url";
import { spawn } from "child_process";
import { existsSync, mkdirSync, readFileSync, writeFileSync } from "fs";

const __filename = fileURLToPath(import.meta.url);
const __dirname = dirname(__filename);

const fastapiDir = join(__dirname, "servers/fastapi");
const nextjsDir = join(__dirname, "servers/nextjs");

const args = process.argv.slice(2);
const hasDevArg = args.includes("--dev") || args.includes("-d");
const isDev = hasDevArg;
const canChangeKeys = process.env.CAN_CHANGE_KEYS !== "false";

const fastapiPort = 8000;
const nextjsPort = 3000;
const appmcpPort = 8001;

const userConfigPath = join(process.env.APP_DATA_DIRECTORY, "userConfig.json");
const userDataDir = dirname(userConfigPath);

// Create user_data directory if it doesn't exist
if (!existsSync(userDataDir)) {
  mkdirSync(userDataDir, { recursive: true });
}

// Setup node_modules for development
const setupNodeModules = () => {
  return new Promise((resolve, reject) => {
    console.log("Setting up node_modules for Next.js...");
    const npmProcess = spawn("npm", ["install"], {
      cwd: nextjsDir,
      stdio: "inherit",
      env: process.env,
    });

    npmProcess.on("error", (err) => {
      console.error("npm install failed:", err);
      reject(err);
    });

    npmProcess.on("exit", (code) => {
      if (code === 0) {
        console.log("npm install completed successfully");
        resolve();
      } else {
        console.error(`npm install failed with exit code: ${code}`);
        reject(new Error(`npm install failed with exit code: ${code}`));
      }
    });
  });
};

process.env.USER_CONFIG_PATH = userConfigPath;

const hasConfiguredValue = (value) =>
  value !== undefined &&
  value !== null &&
  !(typeof value === "string" && value.trim() === "");

// 运行时修改后的 userConfig 应优先于镜像内置环境，避免重启后被覆盖回默认值。
const preferExistingConfig = (existingValue, envValue) =>
  hasConfiguredValue(existingValue) ? existingValue : envValue;

//? UserConfig is only setup if API Keys can be changed
const setupUserConfigFromEnv = () => {
  let existingConfig = {};

  if (existsSync(userConfigPath)) {
    existingConfig = JSON.parse(readFileSync(userConfigPath, "utf8"));
  }

  if (!["ollama", "openai", "google", "anthropic", "custom", "codex"].includes(existingConfig.LLM)) {
    existingConfig.LLM = undefined;
  }

  const customLlmUrlFromEnv = process.env.CUSTOM_LLM_URL || process.env.LLM_BASE_URL;
  const customLlmApiKeyFromEnv =
    process.env.CUSTOM_LLM_API_KEY ||
    process.env.LLM_API_KEY ||
    process.env.OPENAI_API_KEY;
  const customModelFromEnv = process.env.CUSTOM_MODEL || process.env.LLM_MODEL_NAME;

  const userConfig = {
    LLM: preferExistingConfig(existingConfig.LLM, process.env.LLM),
    OPENAI_API_KEY: preferExistingConfig(
      existingConfig.OPENAI_API_KEY,
      process.env.OPENAI_API_KEY
    ),
    OPENAI_MODEL: preferExistingConfig(
      existingConfig.OPENAI_MODEL,
      process.env.OPENAI_MODEL
    ),
    GOOGLE_API_KEY: preferExistingConfig(
      existingConfig.GOOGLE_API_KEY,
      process.env.GOOGLE_API_KEY
    ),
    GOOGLE_MODEL: preferExistingConfig(
      existingConfig.GOOGLE_MODEL,
      process.env.GOOGLE_MODEL
    ),
    OLLAMA_URL: preferExistingConfig(
      existingConfig.OLLAMA_URL,
      process.env.OLLAMA_URL
    ),
    OLLAMA_MODEL: preferExistingConfig(
      existingConfig.OLLAMA_MODEL,
      process.env.OLLAMA_MODEL
    ),
    ANTHROPIC_API_KEY: preferExistingConfig(
      existingConfig.ANTHROPIC_API_KEY,
      process.env.ANTHROPIC_API_KEY
    ),
    ANTHROPIC_MODEL: preferExistingConfig(
      existingConfig.ANTHROPIC_MODEL,
      process.env.ANTHROPIC_MODEL
    ),
    CUSTOM_LLM_URL: preferExistingConfig(
      existingConfig.CUSTOM_LLM_URL,
      customLlmUrlFromEnv
    ),
    CUSTOM_LLM_API_KEY: preferExistingConfig(
      existingConfig.CUSTOM_LLM_API_KEY,
      customLlmApiKeyFromEnv
    ),
    CUSTOM_MODEL: preferExistingConfig(
      existingConfig.CUSTOM_MODEL,
      customModelFromEnv
    ),
    PEXELS_API_KEY: preferExistingConfig(
      existingConfig.PEXELS_API_KEY,
      process.env.PEXELS_API_KEY
    ),
    PIXABAY_API_KEY: preferExistingConfig(
      existingConfig.PIXABAY_API_KEY,
      process.env.PIXABAY_API_KEY
    ),
    IMAGE_PROVIDER: preferExistingConfig(
      existingConfig.IMAGE_PROVIDER,
      process.env.IMAGE_PROVIDER
    ),
    TOOL_CALLS: preferExistingConfig(
      existingConfig.TOOL_CALLS,
      process.env.TOOL_CALLS
    ),
    DISABLE_THINKING: preferExistingConfig(
      existingConfig.DISABLE_THINKING,
      process.env.DISABLE_THINKING
    ),
    EXTENDED_REASONING: preferExistingConfig(
      existingConfig.EXTENDED_REASONING,
      process.env.EXTENDED_REASONING
    ),
    WEB_GROUNDING: preferExistingConfig(
      existingConfig.WEB_GROUNDING,
      process.env.WEB_GROUNDING
    ),
    USE_CUSTOM_URL: preferExistingConfig(
      existingConfig.USE_CUSTOM_URL,
      process.env.USE_CUSTOM_URL
    ),
    COMFYUI_URL: preferExistingConfig(
      existingConfig.COMFYUI_URL,
      process.env.COMFYUI_URL
    ),
    COMFYUI_WORKFLOW: preferExistingConfig(
      existingConfig.COMFYUI_WORKFLOW,
      process.env.COMFYUI_WORKFLOW
    ),
    DALL_E_3_QUALITY: preferExistingConfig(
      existingConfig.DALL_E_3_QUALITY,
      process.env.DALL_E_3_QUALITY
    ),
    GPT_IMAGE_1_5_QUALITY: preferExistingConfig(
      existingConfig.GPT_IMAGE_1_5_QUALITY,
      process.env.GPT_IMAGE_1_5_QUALITY
    ),
    CODEX_MODEL: preferExistingConfig(existingConfig.CODEX_MODEL, process.env.CODEX_MODEL),
    CODEX_ACCESS_TOKEN: existingConfig.CODEX_ACCESS_TOKEN,
    CODEX_REFRESH_TOKEN: existingConfig.CODEX_REFRESH_TOKEN,
    CODEX_TOKEN_EXPIRES: existingConfig.CODEX_TOKEN_EXPIRES,
    CODEX_ACCOUNT_ID: existingConfig.CODEX_ACCOUNT_ID,
  };

  writeFileSync(userConfigPath, JSON.stringify(userConfig));
};

const startServers = async () => {
  const fastApiProcess = spawn(
    "python",
    [
      "-u",
      "server.py",
      "--port",
      fastapiPort.toString(),
      "--reload",
      isDev ? "true" : "false",
    ],
    {
      cwd: fastapiDir,
      stdio: "inherit",
      env: process.env,
    }
  );

  fastApiProcess.on("error", (err) => {
    console.error("FastAPI process failed to start:", err);
  });

  const appmcpProcess = spawn(
    "python",
    ["mcp_server.py", "--port", appmcpPort.toString()],
    {
      cwd: fastapiDir,
      stdio: "ignore",
      env: process.env,
    }
  );

  appmcpProcess.on("error", (err) => {
    console.error("App MCP process failed to start:", err);
  });

  const nextjsProcess = spawn(
    "npx",
    [
      "next",
      isDev ? "dev" : "start",
      "-H",
      "127.0.0.1",
      "-p",
      nextjsPort.toString(),
    ],
    {
      cwd: nextjsDir,
      stdio: "inherit",
      env: process.env,
    }
  );

  nextjsProcess.on("error", (err) => {
    console.error("Next.js process failed to start:", err);
  });

  const ollamaProcess = spawn("ollama", ["serve"], {
    cwd: "/",
    stdio: "inherit",
    env: process.env,
  });

  ollamaProcess.on("error", (err) => {
    console.error("Ollama process failed to start:", err);
  });

  // Keep the Node process alive until both servers exit
  const exitCode = await Promise.race([
    new Promise((resolve) => fastApiProcess.on("exit", resolve)),
    new Promise((resolve) => nextjsProcess.on("exit", resolve)),
    new Promise((resolve) => ollamaProcess.on("exit", resolve)),
  ]);

  console.log(`One of the processes exited. Exit code: ${exitCode}`);
  process.exit(exitCode);
};

// Start nginx service
const startNginx = () => {
  const nginxProcess = spawn("service", ["nginx", "start"], {
    stdio: "inherit",
    env: process.env,
  });

  nginxProcess.on("error", (err) => {
    console.error("Nginx process failed to start:", err);
  });

  nginxProcess.on("exit", (code) => {
    if (code === 0) {
      console.log("Nginx started successfully");
    } else {
      console.error(`Nginx failed to start with exit code: ${code}`);
    }
  });
};

const main = async () => {
  // 跳过开发模式下的 npm install，因为 Dockerfile 已经安装好了
  // if (isDev) {
  //   await setupNodeModules();
  // }

  if (canChangeKeys) {
    setupUserConfigFromEnv();
  }

  startServers();
  startNginx();
};

main();
