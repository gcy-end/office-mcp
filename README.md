# Office MCP Server

MCP server for Office documents (Word / PPT / Excel / PDF).

## Tools

| Tool | Description |
|------|-------------|
| `extract_from_pptx` | Extract text from PPT slides |
| `create_docx` | Create Word document |
| `md_to_docx` | Convert Markdown to Word |
| `extract_text_from_pdf` | Extract text from PDF |
| `create_xlsx` | Create Excel file |

## Usage

```bash
npm install
npm start
```

Configure in `.claude/settings.json`:

```json
{
  "mcp_servers": {
    "office-mcp": {
      "command": "node",
      "args": ["path/to/office-mcp/src/index.js"]
    }
  }
}
```
