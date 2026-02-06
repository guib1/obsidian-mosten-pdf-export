import * as electron from "electron";
import * as fs from "fs/promises";
import path from "path";
import { createReport } from "docx-templates";

import type { BetterExportPdfPluginSettings } from "./main";
import type { DocType, TConfig } from "./modal";

// Template DOCX embutido no plugin (caminho relativo ao plugin)
let cachedTemplateBuffer: Buffer | null = null;

export interface Block {
  type: "h1" | "h2" | "h3" | "h4" | "h5" | "h6" | "p" | "list";
  text: string;
}

/**
 * Obtém o caminho do template DOCX embutido no plugin
 */
export function getTemplateDocxPath(pluginDir: string): string {
  return path.join(pluginDir, "00_Template_Mosten.docx");
}

/**
 * Carrega o template DOCX em memória (com cache)
 */
async function loadTemplate(pluginDir: string): Promise<Buffer> {
  if (cachedTemplateBuffer) {
    return cachedTemplateBuffer;
  }
  const templatePath = getTemplateDocxPath(pluginDir);
  cachedTemplateBuffer = await fs.readFile(templatePath);
  return cachedTemplateBuffer;
}

/**
 * Converte um elemento HTML em blocos de conteúdo estruturado
 */
function htmlElementToBlocks(element: Element): Block[] {
  const tagName = element.tagName.toLowerCase();
  const textContent = element.textContent?.trim() || "";
  const blocks: Block[] = [];

  if (!textContent && tagName !== "img" && tagName !== "table") {
    // Se não tem texto e não é imagem/tabela, verifica filhos recursivamente (exceto para tags de bloco que forçamos)
    if (["div", "span", "section"].includes(tagName) && element.children.length > 0) {
      Array.from(element.children).forEach(child => {
        blocks.push(...htmlElementToBlocks(child));
      });
      return blocks;
    }
    return [];
  }

  switch (tagName) {
    case "h1":
      blocks.push({ type: "h1", text: textContent });
      break;
    case "h2":
      blocks.push({ type: "h2", text: textContent });
      break;
    case "h3":
      blocks.push({ type: "h3", text: textContent });
      break;
    case "h4":
      blocks.push({ type: "h4", text: textContent });
      break;
    case "h5":
      blocks.push({ type: "h5", text: textContent });
      break;
    case "h6":
      blocks.push({ type: "h6", text: textContent });
      break;
    case "p":
      if (textContent) {
        blocks.push({ type: "p", text: textContent });
      }
      break;
    case "ul":
    case "ol":
      Array.from(element.children).forEach((li) => {
        blocks.push({ type: "list", text: li.textContent?.trim() || "" });
      });
      break;
    case "blockquote":
      // Blockquotes como parágrafos com prefixo por enquanto
      blocks.push({ type: "p", text: `> ${textContent}` });
      break;
    case "pre":
    case "code":
      blocks.push({ type: "p", text: textContent });
      break;
    case "table":
      // Tabela convertida para texto simples por enquanto pois docx-templates com array dinâmico é complexo para tabelas genéricas
      blocks.push({ type: "p", text: extractTableContent(element) });
      break;
    default:
      if (element.children.length > 0) {
        Array.from(element.children).forEach((child) => {
          blocks.push(...htmlElementToBlocks(child));
        });
      } else if (textContent) {
        blocks.push({ type: "p", text: textContent });
      }
      break;
  }
  return blocks;
}

/**
 * Extrai conteúdo de tabela como texto formatado
 */
function extractTableContent(table: Element): string {
  const rows = table.querySelectorAll("tr");
  let content = "\n";
  rows.forEach((row) => {
    const cells = row.querySelectorAll("td, th");
    const rowContent = Array.from(cells)
      .map((cell) => cell.textContent?.trim() || "")
      .join(" | ");
    content += `| ${rowContent} |\n`;
  });
  return content + "\n";
}

/**
 * Extrai blocos do documento HTML renderizado
 */
function extractBlocksFromDoc(doc: Document): Block[] {
  const container = doc.querySelector(".markdown-preview-view");
  if (!container) {
    return [{ type: 'p', text: doc.body.textContent || "" }];
  }

  const blocks: Block[] = [];
  const children = container.children;

  for (let i = 0; i < children.length; i++) {
    const child = children[i];
    if (child.classList.contains("print")) {
      const innerContainer = child.querySelector(".markdown-preview-view");
      if (innerContainer) {
        for (let j = 0; j < innerContainer.children.length; j++) {
          blocks.push(...htmlElementToBlocks(innerContainer.children[j]));
        }
      }
    } else {
      blocks.push(...htmlElementToBlocks(child));
    }
  }

  return blocks;
}

/**
 * Exporta o documento para DOCX usando o template Mosten
 */
export async function exportToDocx(
  outputFile: string,
  config: TConfig & BetterExportPdfPluginSettings,
  { doc, frontMatter, file }: DocType,
  pluginDir: string
): Promise<void> {
  console.log("Exporting to DOCX:", outputFile);

  try {
    const template = await loadTemplate(pluginDir);
    const blocks = extractBlocksFromDoc(doc);
    const title = frontMatter?.title || file.basename;

    // Gera o DOCX passandos os blocos
    const buffer = await createReport({
      template,
      data: {
        title,
        blocks, // Passa array de blocos para o loop no template
        author: frontMatter?.author || "",
        date: new Date().toLocaleDateString("pt-BR"),
      },
      cmdDelimiter: ["+++", "+++"],
    });

    await fs.writeFile(outputFile, Buffer.from(buffer));

    if (config.open) {
      // @ts-ignore
      electron.remote.shell.openPath(outputFile);
    }
  } catch (error) {
    console.error("Error exporting to DOCX:", error);
    throw error;
  }
}

export async function getOutputDocxFile(
  filename: string,
  isTimestamp?: boolean
): Promise<string | undefined> {
  // @ts-ignore
  const result = await electron.remote.dialog.showSaveDialog({
    title: "Export to DOCX",
    defaultPath: filename + (isTimestamp ? "-" + Date.now() : "") + ".docx",
    filters: [
      { name: "Word Document", extensions: ["docx"] },
      { name: "All Files", extensions: ["*"] },
    ],
    properties: ["showOverwriteConfirmation", "createDirectory"],
  });

  if (result.canceled) {
    return;
  }
  return result.filePath;
}
