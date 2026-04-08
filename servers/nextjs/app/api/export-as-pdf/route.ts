import path from "path";
import fs from "fs";
import puppeteer from "puppeteer";

import { sanitizeFilename } from "@/app/(presentation-generator)/utils/others";
import { NextResponse, NextRequest } from "next/server";

export async function POST(req: NextRequest) {
  const { id, title } = await req.json();
  if (!id) {
    return NextResponse.json(
      { error: "Missing Presentation ID" },
      { status: 400 }
    );
  }
  const browser = await puppeteer.launch({
    executablePath: process.env.PUPPETEER_EXECUTABLE_PATH,
    headless: true,
    args: [
      "--no-sandbox",
      "--disable-setuid-sandbox",
      "--disable-dev-shm-usage",
      "--disable-gpu",
      "--disable-web-security",
      "--disable-background-timer-throttling",
      "--disable-backgrounding-occluded-windows",
      "--disable-renderer-backgrounding",
      "--disable-features=TranslateUI",
      "--disable-ipc-flooding-protection",
    ],
  });
  const page = await browser.newPage();
  await page.setViewport({ width: 1280, height: 720 });
  page.setDefaultNavigationTimeout(300000);
  page.setDefaultTimeout(300000);

  await page.goto(`http://localhost/pdf-maker?id=${id}`, {
    waitUntil: "networkidle0",
    timeout: 300000,
  });

  // 等待 React 渲染完成且有 slides
  await page.waitForFunction(
    `
    () => {
      const slides = document.querySelectorAll('[data-speaker-note]');
      return slides.length > 0;
    }
    `,
    { timeout: 30000 }
  );

  // 等待主题 CSS 变量被应用到 presentation-slides-wrapper
  await page.waitForFunction(
    `
    () => {
      const el = document.getElementById('presentation-slides-wrapper');
      if (!el) return false;
      const style = window.getComputedStyle(el);
      const primaryColor = style.getPropertyValue('--graph-0');
      return primaryColor && primaryColor.trim().length > 0;
    }
    `,
    { timeout: 30000 }
  );

  // 额外等待确保 React 组件已使用 CSS 变量重新渲染
  // 问题：CSS 变量设置了，但组件还没重新渲染
  await new Promise((resolve) => setTimeout(resolve, 3000));

  // 等待所有图片加载完成
  try {
    await page.waitForFunction(
      `
      () => {
        const images = Array.from(document.querySelectorAll('img'));
        if (images.length === 0) return true;
        return images.every(img => img.complete && img.naturalWidth > 0);
      }
      `,
      { timeout: 15000 }
    );
  } catch (error) {
    console.log("Warning: Some images may not have loaded:", error);
  }

  // 等待字体加载完成
  try {
    await page.evaluate(() => document.fonts.ready);
  } catch (error) {
    console.log("Warning: Fonts may not have loaded:", error);
  }

  // 轮询等待样式传播 - 检查 slide 内元素实际计算颜色不是默认黑色
  // 问题：Puppeteer 在 React 完全渲染并应用主题前就截图了
  const maxRetries = 30;
  let themedContentLoaded = false;
  for (let i = 0; i < maxRetries; i++) {
    const result = await page.evaluate(() => {
      const wrapper = document.getElementById('presentation-slides-wrapper');
      const slides = document.querySelectorAll('[data-speaker-note]');
      
      // 检查 wrapper 的 CSS 变量
      let graph0 = 'not found';
      if (wrapper) {
        const style = window.getComputedStyle(wrapper);
        graph0 = style.getPropertyValue('--graph-0');
      }
      
      // 检查第一个 slide 的颜色 - 检查标题和装饰元素
      let hasColor = false;
      if (slides.length > 0) {
        const firstSlide = slides[0];
        // 检查标题元素
        const headings = firstSlide.querySelectorAll('h1, h2, h3');
        for (const h of headings) {
          const style = window.getComputedStyle(h);
          const color = style.color;
          // 如果颜色不是黑色，说明主题已应用
          if (color && color !== 'rgb(0, 0, 0)' && color !== 'rgba(0, 0, 0, 1)') {
            hasColor = true;
            break;
          }
        }
        // 也检查装饰元素（如左侧边框）
        if (!hasColor) {
          const decorations = firstSlide.querySelectorAll('[style*="background"]');
          for (const d of decorations) {
            const style = window.getComputedStyle(d);
            const bg = style.backgroundColor;
            if (bg && bg !== 'rgba(0, 0, 0, 0)' && bg !== 'transparent') {
              hasColor = true;
              break;
            }
          }
        }
      }
      
      return { graph0, hasColor, slidesCount: slides.length };
    });
    
    console.log(`PDF Export Poll ${i}:`, JSON.stringify(result));
    
    if (result.hasColor && result.graph0 !== 'not found') {
      themedContentLoaded = true;
      break;
    }
    await new Promise(resolve => setTimeout(resolve, 500));
  }
  if (!themedContentLoaded) {
    console.log("Warning: Themed content may not have loaded after polling");
  }

  // 额外等待确保 CSS 变量完全传播到所有元素，并且 React 完成重新渲染
  await new Promise((resolve) => setTimeout(resolve, 5000));

  const pdfBuffer = await page.pdf({
    width: "1280px",
    height: "720px",
    printBackground: true,
    margin: { top: 0, right: 0, bottom: 0, left: 0 },
  });

  browser.close();

  const sanitizedTitle = sanitizeFilename(title ?? "presentation");
  const appDataDirectory = process.env.APP_DATA_DIRECTORY!;
  if (!appDataDirectory) {
    return NextResponse.json({
      error: "App data directory not found",
      status: 500,
    });
  }
  const destinationPath = path.join(
    appDataDirectory,
    "exports",
    `${sanitizedTitle}.pdf`
  );
  await fs.promises.mkdir(path.dirname(destinationPath), { recursive: true });
  await fs.promises.writeFile(destinationPath, pdfBuffer);

  return NextResponse.json({
    success: true,
    path: destinationPath,
  });
}
