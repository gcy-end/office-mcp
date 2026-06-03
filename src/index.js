import { Server } from "@modelcontextprotocol/sdk/server/index.js";
import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import {
  CallToolRequestSchema,
  ListToolsRequestSchema,
} from "@modelcontextprotocol/sdk/types.js";

// Tool implementations
import { extractFromPptx } from "./tools/pptx.js";
import { createDocx, mdToDocx } from "./tools/docx.js";
import { extractTextFromPdf } from "./tools/pdf.js";
import { createXlsx } from "./tools/xlsx.js";

const TOOLS = [
  {
    name: "extract_from_pptx",
    description: "提取 PPT 文件中的文本内容（包括每张幻灯片的标题、正文和备注）",
    inputSchema: {
      type: "object",
      properties: {
        file_path: {
          type: "string",
          description: "PPT 文件路径",
        },
        include_notes: {
          type: "boolean",
          description: "是否包含演讲者备注（默认 false）",
          default: false,
        },
      },
      required: ["file_path"],
    },
  },
  {
    name: "create_docx",
    description: "创建 Word 文档，支持标题、段落、表格、列表和图片",
    inputSchema: {
      type: "object",
      properties: {
        output_path: {
          type: "string",
          description: "输出文件路径（.docx）",
        },
        title: {
          type: "string",
          description: "文档标题",
        },
        sections: {
          type: "array",
          description: "文档内容块（支持 paragraph、heading、table、list、image 类型）",
          items: { type: "object" },
        },
      },
      required: ["output_path", "title", "sections"],
    },
  },
  {
    name: "md_to_docx",
    description: "将 Markdown 文本转换为 Word 文档",
    inputSchema: {
      type: "object",
      properties: {
        output_path: {
          type: "string",
          description: "输出文件路径（.docx）",
        },
        markdown: {
          type: "string",
          description: "Markdown 格式的文本内容",
        },
      },
      required: ["output_path", "markdown"],
    },
  },
  {
    name: "extract_text_from_pdf",
    description: "提取 PDF 文件中的文本内容",
    inputSchema: {
      type: "object",
      properties: {
        file_path: {
          type: "string",
          description: "PDF 文件路径",
        },
      },
      required: ["file_path"],
    },
  },
  {
    name: "create_xlsx",
    description: "创建 Excel 文件，支持多工作表、表头样式和数据类型",
    inputSchema: {
      type: "object",
      properties: {
        output_path: {
          type: "string",
          description: "输出文件路径（.xlsx）",
        },
        sheets: {
          type: "array",
          description: "工作表列表",
          items: {
            type: "object",
            properties: {
              name: { type: "string", description: "工作表名称" },
              headers: {
                type: "array",
                items: { type: "string" },
                description: "表头行",
              },
              rows: {
                type: "array",
                items: {
                  type: "array",
                  items: { type: ["string", "number", "boolean", "null"] },
                },
                description: "数据行",
              },
            },
            required: ["name", "headers", "rows"],
          },
        },
      },
      required: ["output_path", "sheets"],
    },
  },
];

const server = new Server(
  { name: "office-mcp", version: "1.0.0" },
  { capabilities: { tools: {} } }
);

server.setRequestHandler(ListToolsRequestSchema, async () => ({ tools: TOOLS }));

server.setRequestHandler(CallToolRequestSchema, async (request) => {
  const { name, arguments: args } = request.params;

  try {
    switch (name) {
      case "extract_from_pptx":
        return { content: [{ type: "text", text: await extractFromPptx(args.file_path, args.include_notes) }] };
      case "create_docx":
        return { content: [{ type: "text", text: await createDocx(args.output_path, args.title, args.sections) }] };
      case "md_to_docx":
        return { content: [{ type: "text", text: await mdToDocx(args.output_path, args.markdown) }] };
      case "extract_text_from_pdf":
        return { content: [{ type: "text", text: await extractTextFromPdf(args.file_path) }] };
      case "create_xlsx":
        return { content: [{ type: "text", text: await createXlsx(args.output_path, args.sheets) }] };
      default:
        throw new Error(`Unknown tool: ${name}`);
    }
  } catch (error) {
    return {
      content: [{ type: "text", text: `错误: ${error.message}` }],
      isError: true,
    };
  }
});

async function main() {
  const transport = new StdioServerTransport();
  await server.connect(transport);
}

main().catch(console.error);
