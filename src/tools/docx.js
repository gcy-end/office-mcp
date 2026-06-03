import {
  Document,
  Packer,
  Paragraph,
  TextRun,
  HeadingLevel,
  Table,
  TableRow,
  TableCell,
  ImageRun,
  AlignmentType,
  LevelFormat,
  convertInchesToTwip,
} from "docx";
import fs from "fs/promises";
import path from "path";

/**
 * 创建 Word 文档
 */
export async function createDocx(outputPath, title, sections) {
  const children = [];

  // Title
  children.push(
    new Paragraph({
      text: title,
      heading: HeadingLevel.TITLE,
      alignment: AlignmentType.CENTER,
      spacing: { after: 400 },
    })
  );

  for (const section of sections) {
    switch (section.type) {
      case "heading": {
        const level = section.level || 1;
        const headingMap = { 1: HeadingLevel.HEADING_1, 2: HeadingLevel.HEADING_2, 3: HeadingLevel.HEADING_3 };
        children.push(
          new Paragraph({
            text: section.text,
            heading: headingMap[level] || HeadingLevel.HEADING_1,
            spacing: { before: 300, after: 200 },
          })
        );
        break;
      }
      case "paragraph":
        children.push(
          new Paragraph({
            children: [
              new TextRun({
                text: section.text,
                bold: section.bold || false,
                italics: section.italic || false,
                size: section.size || 24,
              }),
            ],
            spacing: { after: 200 },
          })
        );
        break;
      case "table": {
        const rows = section.rows || [];
        const tableRows = rows.map(
          (row, rowIndex) =>
            new TableRow({
              children: row.map(
                (cell) =>
                  new TableCell({
                    children: [
                      new Paragraph({
                        text: String(cell),
                        bold: rowIndex === 0,
                        alignment: rowIndex === 0 ? AlignmentType.CENTER : AlignmentType.LEFT,
                      }),
                    ],
                  })
              ),
            })
        );
        children.push(new Table({ rows: tableRows }));
        children.push(new Paragraph({ spacing: { after: 200 } }));
        break;
      }
      case "list": {
        const items = section.items || [];
        for (let i = 0; i < items.length; i++) {
          children.push(
            new Paragraph({
              text: `${section.ordered ? `${i + 1}.` : "•"} ${items[i]}`,
              spacing: { after: 100 },
              indent: { left: convertInchesToTwip(0.5) },
            })
          );
        }
        break;
      }
      case "image": {
        const imageBuffer = await fs.readFile(section.path);
        children.push(
          new Paragraph({
            children: [
              new ImageRun({
                data: imageBuffer,
                transformation: {
                  width: section.width || 400,
                  height: section.height || 300,
                },
              }),
            ],
            alignment: AlignmentType.CENTER,
            spacing: { before: 200, after: 200 },
          })
        );
        break;
      }
    }
  }

  const doc = new Document({ sections: [{ children }] });
  const buffer = await Packer.toBuffer(doc);

  await fs.mkdir(path.dirname(path.resolve(outputPath)), { recursive: true });
  await fs.writeFile(outputPath, buffer);

  return `文档已创建: ${path.resolve(outputPath)}`;
}

/**
 * 简单的 Markdown 转 Word（支持标题、段落、列表）
 */
export async function mdToDocx(outputPath, markdown) {
  const lines = markdown.split("\n");
  const sections = [];
  let inList = false;
  let listItems = [];
  let ordered = false;

  function flushList() {
    if (listItems.length) {
      sections.push({ type: "list", items: [...listItems], ordered });
      listItems = [];
      inList = false;
    }
  }

  for (const line of lines) {
    // Heading
    const headingMatch = line.match(/^(#{1,3})\s+(.+)/);
    if (headingMatch) {
      flushList();
      sections.push({ type: "heading", text: headingMatch[2], level: headingMatch[1].length });
      continue;
    }

    // Unordered list
    const ulMatch = line.match(/^[-*+]\s+(.+)/);
    if (ulMatch) {
      if (!inList || ordered) flushList();
      inList = true;
      ordered = false;
      listItems.push(ulMatch[1]);
      continue;
    }

    // Ordered list
    const olMatch = line.match(/^\d+[.)]\s+(.+)/);
    if (olMatch) {
      if (!inList || !ordered) flushList();
      inList = true;
      ordered = true;
      listItems.push(olMatch[1]);
      continue;
    }

    // Empty line
    if (!line.trim()) {
      flushList();
      continue;
    }

    // Paragraph
    flushList();
    sections.push({ type: "paragraph", text: line });
  }

  flushList();

  return await createDocx(outputPath, "文档", sections);
}
