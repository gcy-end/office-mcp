import fs from "fs/promises";

/**
 * 提取 PDF 文本（通过解析 PDF 内容流）
 * 轻量实现，不依赖 pdf-parse 的大型依赖
 */
export async function extractTextFromPdf(filePath) {
  const data = await fs.readFile(filePath);
  const content = data.toString("latin1");

  // Extract text between parentheses in PDF streams
  const textMatches = [];
  let inStream = false;
  let streamContent = "";

  // Split by lines and look for text operators
  const lines = content.split("\n");
  for (const line of lines) {
    // Extract text between parentheses followed by Tj or TJ
    const tjMatches = line.match(/\(([^)]*)\)\s*Tj/g);
    if (tjMatches) {
      for (const m of tjMatches) {
        const text = m.match(/\(([^)]*)\)/)[1];
        if (text.length > 1) textMatches.push(text);
      }
    }

    // TJ arrays
    const tjArrayMatch = line.match(/\[(.*?)\]\s*TJ/);
    if (tjArrayMatch) {
      const parts = tjArrayMatch[1].match(/\(([^)]*)\)/g);
      if (parts) {
        const text = parts.map((p) => p.slice(1, -1)).join("");
        if (text.trim()) textMatches.push(text);
      }
    }
  }

  if (textMatches.length === 0) {
    // Fallback: try pdf-parse if available
    try {
      const pdfParse = (await import("pdf-parse")).default;
      const result = await pdfParse(data);
      if (result.text && result.text.trim()) {
        return `文件: ${filePath}\n页数: ${result.numpages || "?"}\n\n${result.text.trim()}`;
      }
    } catch {
      // pdf-parse might not be installed or working
    }
    return `文件: ${filePath}\n（无法提取文本，PDF 可能为扫描件或包含加密内容）`;
  }

  let result = `文件: ${filePath}\n\n`;
  result += textMatches.join(" ").replace(/\s+/g, " ").trim();

  // Try to get page count
  const pageCount = (content.match(/\/Type\s*\/Page[^s]/g) || []).length;
  if (pageCount) {
    result = `文件: ${filePath}\n页数: ${pageCount}\n\n${result}`;
  }

  return result.trim();
}
