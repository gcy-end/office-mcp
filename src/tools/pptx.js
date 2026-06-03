import JSZip from "jszip";
import fs from "fs/promises";

/**
 * 解析 PPTX 中的一个 slide XML，提取文本
 */
function extractSlideText(xmlContent, slideNum) {
  const text = { slide: slideNum, title: "", body: [] };
  const titleMatch = xmlContent.match(/<a:t[^>]*>([^<]+)<\/a:t>/g);
  if (titleMatch) {
    const texts = titleMatch.map((t) => t.replace(/<\/?a:t[^>]*>/g, ""));
    text.title = texts[0] || "";
    text.body = texts.slice(1);
  }
  return text;
}

/**
 * 解析备注 XML 提取文本
 */
function extractNotesText(xmlContent) {
  const matches = xmlContent.match(/<a:t[^>]*>([^<]+)<\/a:t>/g);
  if (!matches) return "";
  return matches.map((t) => t.replace(/<\/?a:t[^>]*>/g, "")).join("\n");
}

export async function extractFromPptx(filePath, includeNotes = false) {
  const data = await fs.readFile(filePath);
  const zip = await JSZip.loadAsync(data);

  // Get slide files sorted
  const slideFiles = Object.keys(zip.files)
    .filter((name) => /^ppt\/slides\/slide\d+\.xml$/.test(name))
    .sort();

  const slides = [];
  let notes = [];

  for (const slideFile of slideFiles) {
    const slideNum = parseInt(slideFile.match(/slide(\d+)\.xml/)[1]);
    const content = await zip.files[slideFile].async("text");
    slides.push(extractSlideText(content, slideNum));

    // Extract notes if requested
    if (includeNotes) {
      const notesFile = slideFile.replace("slides/", "notesSlides/").replace("slide", "notesSlide");
      if (zip.files[notesFile]) {
        const notesContent = await zip.files[notesFile].async("text");
        notes.push({ slide: slideNum, text: extractNotesText(notesContent) });
      }
    }
  }

  let result = `文件: ${filePath}\n幻灯片总数: ${slides.length}\n\n`;
  for (const slide of slides) {
    result += `--- 幻灯片 ${slide.slide} ---\n`;
    if (slide.title) result += `标题: ${slide.title}\n`;
    if (slide.body.length) result += `内容:\n  ${slide.body.join("\n  ")}\n`;
    result += "\n";
  }

  if (includeNotes && notes.length) {
    result += "--- 演讲者备注 ---\n";
    for (const note of notes) {
      result += `幻灯片 ${note.slide}:\n  ${note.text}\n\n`;
    }
  }

  return result.trim();
}
