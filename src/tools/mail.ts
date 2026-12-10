import { z } from "zod";
import fs from "fs";
import path from "path";
import { getGraphClient } from "../graphClient.js";
import { handleGraphError } from "../utils/errors.js";
import type { SendMailPayload, MailRecipient, FileAttachment } from "../types.js";

// Limite Graph sendMail: ~4MB totali per richiesta. Tieniamo margine.
const MAX_TOTAL_ATTACHMENTS_BYTES = 3 * 1024 * 1024; // 3 MB

function guessContentType(filename: string): string {
  const ext = path.extname(filename).toLowerCase();
  const map: Record<string, string> = {
    ".pdf": "application/pdf",
    ".doc": "application/msword",
    ".docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    ".xls": "application/vnd.ms-excel",
    ".xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    ".ppt": "application/vnd.ms-powerpoint",
    ".pptx": "application/vnd.openxmlformats-officedocument.presentationml.presentation",
    ".txt": "text/plain",
    ".csv": "text/csv",
    ".html": "text/html",
    ".htm": "text/html",
    ".json": "application/json",
    ".xml": "application/xml",
    ".zip": "application/zip",
    ".png": "image/png",
    ".jpg": "image/jpeg",
    ".jpeg": "image/jpeg",
    ".gif": "image/gif",
    ".svg": "image/svg+xml",
  };
  return map[ext] ?? "application/octet-stream";
}

function buildAttachments(paths: string[]): FileAttachment[] {
  const result: FileAttachment[] = [];
  let totalBytes = 0;
  for (const p of paths) {
    if (!fs.existsSync(p)) {
      throw new Error(`File allegato non trovato: ${p}`);
    }
    const stat = fs.statSync(p);
    if (!stat.isFile()) {
      throw new Error(`Il path indicato non è un file: ${p}`);
    }
    totalBytes += stat.size;
    if (totalBytes > MAX_TOTAL_ATTACHMENTS_BYTES) {
      throw new Error(
        `Allegati troppo grandi: il totale supera ${MAX_TOTAL_ATTACHMENTS_BYTES / (1024 * 1024)} MB. ` +
          `Graph sendMail con allegati inline ha un limite ~4MB.`
      );
    }
    const buffer = fs.readFileSync(p);
    result.push({
      "@odata.type": "#microsoft.graph.fileAttachment",
      name: path.basename(p),
      contentType: guessContentType(p),
      contentBytes: buffer.toString("base64"),
    });
  }
  return result;
}

// ── Schemas ──────────────────────────────────────────────

export const SendMailInputSchema = z
  .object({
    to: z
      .union([z.string().email(), z.array(z.string().email()).min(1)])
      .describe("Destinatario/i: un indirizzo email o un array di indirizzi"),
    subject: z
      .string()
      .min(1, "L'oggetto non può essere vuoto")
      .max(998, "L'oggetto non può superare 998 caratteri")
      .describe("Oggetto della mail"),
    body: z
      .string()
      .min(1, "Il corpo della mail non può essere vuoto")
      .describe("Contenuto della mail (HTML o testo semplice)"),
    cc: z
      .union([z.string().email(), z.array(z.string().email())])
      .optional()
      .describe("Destinatario/i in copia (opzionale)"),
    content_type: z
      .enum(["HTML", "Text"])
      .default("HTML")
      .describe("Tipo di contenuto: HTML (default) o Text"),
    attachments: z
      .array(z.string().min(1))
      .optional()
      .describe(
        "Lista di percorsi assoluti a file locali da allegare. Limite totale ~3 MB (Graph sendMail inline)."
      ),
    mailbox: z
      .string()
      .email()
      .optional()
      .describe(
        "Casella da cui inviare (es. df@dfsolutions.it). Se omesso invia dalla casella dell'utente autenticato (f.modolo@). Per una casella diversa servono il permesso Exchange 'Invia come' e lo scope Mail.Send.Shared"
      ),
  })
  .strict();

export type SendMailInput = z.infer<typeof SendMailInputSchema>;

export const ReplyMailInputSchema = z
  .object({
    message_id: z
      .string()
      .min(1, "L'ID del messaggio è obbligatorio")
      .describe("ID del messaggio a cui rispondere (ottenibile da outlook_email_search)"),
    body: z
      .string()
      .min(1, "Il corpo della risposta non può essere vuoto")
      .describe("Contenuto della risposta (HTML o testo semplice)"),
    reply_all: z
      .boolean()
      .default(false)
      .describe("Se true, risponde a tutti i destinatari (default: false)"),
    mailbox: z
      .string()
      .email()
      .optional()
      .describe(
        "Casella in cui si trova il messaggio e da cui parte la risposta (es. df@dfsolutions.it). Se omesso invia dalla casella dell'utente autenticato (f.modolo@). Per una casella diversa servono il permesso Exchange 'Invia come' e lo scope Mail.Send.Shared"
      ),
  })
  .strict();

export type ReplyMailInput = z.infer<typeof ReplyMailInputSchema>;

export const GetAttachmentsInputSchema = z
  .object({
    message_id: z
      .string()
      .min(1, "L'ID del messaggio è obbligatorio")
      .describe("ID del messaggio di cui scaricare gli allegati (ottenibile da outlook_email_search)"),
    save_to: z
      .string()
      .optional()
      .describe("Percorso cartella dove salvare gli allegati (opzionale, default: cartella corrente)"),
    mailbox: z
      .string()
      .email()
      .optional()
      .describe("Casella delegata/condivisa (es. df@dfsolutions.it). Se omesso usa la casella dell'utente autenticato"),
  })
  .strict();

export type GetAttachmentsInput = z.infer<typeof GetAttachmentsInputSchema>;

export const ReadMailInputSchema = z
  .object({
    message_id: z
      .string()
      .min(1, "L'ID del messaggio è obbligatorio")
      .describe("ID del messaggio (da m365_search_shared_mail o outlook_email_search)"),
    mailbox: z
      .string()
      .email()
      .optional()
      .describe("Casella in cui si trova il messaggio (es. df@dfsolutions.it). Se omesso usa la casella dell'utente autenticato"),
  })
  .strict();

export type ReadMailInput = z.infer<typeof ReadMailInputSchema>;

// ── Helpers ──────────────────────────────────────────────

function mailboxBase(mailbox?: string): string {
  return mailbox ? `/users/${encodeURIComponent(mailbox)}` : "/me";
}

function htmlToText(html: string): string {
  return html
    .replace(/<(script|style)[\s\S]*?<\/\1>/gi, "")
    .replace(/<br\s*\/?>/gi, "\n")
    .replace(/<\/?(p|div|tr|li|h[1-6])\b[^>]*>/gi, "\n")
    .replace(/<[^>]+>/g, "")
    .replace(/&nbsp;/g, " ")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&#39;/g, "'")
    .replace(/&#(\d+);/g, (_m, n) => String.fromCodePoint(Number(n)))
    .replace(/&#x([0-9a-f]+);/gi, (_m, n) => String.fromCodePoint(parseInt(n, 16)))
    .replace(/&amp;/g, "&")
    .replace(/﻿/g, "")
    .replace(/[ \t]+\n/g, "\n")
    .replace(/\n{3,}/g, "\n\n")
    .trim();
}

function addressList(list?: Array<{ emailAddress?: { name?: string; address?: string } }>): string {
  return (list ?? [])
    .map((r) => {
      const name = r.emailAddress?.name;
      const addr = r.emailAddress?.address ?? "";
      return name && name !== addr ? `${name} <${addr}>` : addr;
    })
    .join(", ");
}

function toRecipients(emails: string | string[]): MailRecipient[] {
  const list = Array.isArray(emails) ? emails : [emails];
  return list.map((addr) => ({ emailAddress: { address: addr } }));
}

// ── Handlers ─────────────────────────────────────────────

export async function handleSendMail(params: SendMailInput): Promise<{
  content: Array<{ type: "text"; text: string }>;
  structuredContent?: Record<string, unknown>;
}> {
  try {
    const client = await getGraphClient();

    const attachments =
      params.attachments && params.attachments.length > 0
        ? buildAttachments(params.attachments)
        : undefined;

    const payload: SendMailPayload = {
      message: {
        subject: params.subject,
        body: {
          contentType: params.content_type,
          content: params.body,
        },
        toRecipients: toRecipients(params.to),
        ...(params.cc ? { ccRecipients: toRecipients(params.cc) } : {}),
        ...(attachments ? { attachments } : {}),
      },
    };

    await client.api(`${mailboxBase(params.mailbox)}/sendMail`).post(payload);

    const recipients = Array.isArray(params.to) ? params.to.join(", ") : params.to;
    const attachmentNames = attachments?.map((a) => a.name) ?? [];
    const fromMailbox = params.mailbox ?? "casella dell'utente autenticato";
    const output = {
      status: "sent",
      from: fromMailbox,
      to: recipients,
      subject: params.subject,
      attachments: attachmentNames,
    };

    const attachmentSuffix =
      attachmentNames.length > 0
        ? ` con ${attachmentNames.length} allegato/i: ${attachmentNames.join(", ")}`
        : "";

    return {
      content: [
        {
          type: "text" as const,
          text: `Mail inviata da ${fromMailbox} a ${recipients} — oggetto: "${params.subject}"${attachmentSuffix}`,
        },
      ],
      structuredContent: output,
    };
  } catch (error) {
    return {
      content: [{ type: "text" as const, text: handleGraphError(error) }],
    };
  }
}

export async function handleReplyMail(params: ReplyMailInput): Promise<{
  content: Array<{ type: "text"; text: string }>;
  structuredContent?: Record<string, unknown>;
}> {
  try {
    const client = await getGraphClient();

    const base = `${mailboxBase(params.mailbox)}/messages/${encodeURIComponent(params.message_id)}`;
    const endpoint = params.reply_all ? `${base}/replyAll` : `${base}/reply`;

    await client.api(endpoint).post({
      comment: params.body,
    });

    const action = params.reply_all ? "Risposta a tutti" : "Risposta";
    const output = {
      status: "replied",
      message_id: params.message_id,
      reply_all: params.reply_all,
      from: params.mailbox ?? "casella dell'utente autenticato",
    };

    return {
      content: [
        {
          type: "text" as const,
          text: `${action} inviata da ${params.mailbox ?? "casella dell'utente autenticato"} al messaggio ${params.message_id}`,
        },
      ],
      structuredContent: output,
    };
  } catch (error) {
    return {
      content: [{ type: "text" as const, text: handleGraphError(error) }],
    };
  }
}

export async function handleGetAttachments(params: GetAttachmentsInput): Promise<{
  content: Array<{ type: "text"; text: string }>;
  structuredContent?: Record<string, unknown>;
}> {
  try {
    const client = await getGraphClient();

    const response = await client
      .api(
        params.mailbox
          ? `/users/${encodeURIComponent(params.mailbox)}/messages/${encodeURIComponent(params.message_id)}/attachments`
          : `/me/messages/${encodeURIComponent(params.message_id)}/attachments`
      )
      .get();

    const attachments = response.value as Array<{
      id: string;
      name: string;
      contentType: string;
      size: number;
      contentBytes?: string;
      "@odata.type": string;
    }>;

    if (!attachments || attachments.length === 0) {
      return {
        content: [
          {
            type: "text" as const,
            text: "Nessun allegato trovato per questo messaggio.",
          },
        ],
      };
    }

    const saveDir = params.save_to ?? ".";
    if (!fs.existsSync(saveDir)) {
      fs.mkdirSync(saveDir, { recursive: true });
    }

    const savedFiles: Array<{ name: string; path: string; size: number; contentType: string }> = [];

    for (const att of attachments) {
      if (att["@odata.type"] === "#microsoft.graph.fileAttachment" && att.contentBytes) {
        const filePath = path.join(saveDir, att.name);
        const buffer = Buffer.from(att.contentBytes, "base64");
        fs.writeFileSync(filePath, buffer);
        savedFiles.push({
          name: att.name,
          path: filePath,
          size: att.size,
          contentType: att.contentType,
        });
      }
    }

    if (savedFiles.length === 0) {
      return {
        content: [
          {
            type: "text" as const,
            text: `Trovati ${attachments.length} allegati ma nessuno è un file scaricabile (potrebbero essere riferimenti o elementi inline).`,
          },
        ],
      };
    }

    const output = {
      status: "downloaded",
      message_id: params.message_id,
      attachments: savedFiles,
    };

    const fileList = savedFiles
      .map((f) => `- ${f.name} (${(f.size / 1024).toFixed(1)} KB) → ${f.path}`)
      .join("\n");

    return {
      content: [
        {
          type: "text" as const,
          text: `${savedFiles.length} allegato/i scaricato/i:\n${fileList}`,
        },
      ],
      structuredContent: output,
    };
  } catch (error) {
    return {
      content: [{ type: "text" as const, text: handleGraphError(error) }],
    };
  }
}

export async function handleReadMail(params: ReadMailInput): Promise<{
  content: Array<{ type: "text"; text: string }>;
  structuredContent?: Record<string, unknown>;
}> {
  try {
    const client = await getGraphClient();
    const base = `${mailboxBase(params.mailbox)}/messages/${encodeURIComponent(params.message_id)}`;

    const m = await client
      .api(base)
      .select(
        "id,subject,from,toRecipients,ccRecipients,receivedDateTime,sentDateTime,body,hasAttachments,isRead,importance,webLink,conversationId"
      )
      .get();

    let attachments: Array<{ name: string; size: number; contentType: string }> = [];
    if (m.hasAttachments) {
      const att = await client.api(`${base}/attachments`).select("name,size,contentType,isInline").get();
      attachments = (att.value ?? [])
        .filter((a: any) => !a.isInline)
        .map((a: any) => ({ name: a.name, size: a.size, contentType: a.contentType }));
    }

    const rawBody: string = m.body?.content ?? "";
    let text = m.body?.contentType === "html" ? htmlToText(rawBody) : rawBody.trim();
    const MAX_BODY = 20000;
    const truncated = text.length > MAX_BODY;
    if (truncated) text = text.substring(0, MAX_BODY);

    const output = {
      id: m.id,
      mailbox: params.mailbox ?? "casella dell'utente autenticato",
      subject: m.subject ?? "(nessun oggetto)",
      from: addressList(m.from ? [m.from] : []),
      to: addressList(m.toRecipients),
      cc: addressList(m.ccRecipients),
      date: m.receivedDateTime ?? m.sentDateTime ?? "",
      is_read: m.isRead,
      importance: m.importance,
      attachments,
      body: text,
      body_truncated: truncated,
      web_link: m.webLink,
      conversation_id: m.conversationId,
    };

    const attLine =
      attachments.length > 0
        ? `Allegati: ${attachments.map((a) => `${a.name} (${(a.size / 1024).toFixed(0)} KB)`).join(", ")}\n`
        : "";

    return {
      content: [
        {
          type: "text" as const,
          text:
            `Oggetto: ${output.subject}\nDa: ${output.from}\nA: ${output.to}\n` +
            (output.cc ? `Cc: ${output.cc}\n` : "") +
            `Data: ${output.date}\n${attLine}\n${text}` +
            (truncated ? "\n\n[testo troncato a 20.000 caratteri]" : ""),
        },
      ],
      structuredContent: output,
    };
  } catch (error) {
    return {
      content: [{ type: "text" as const, text: handleGraphError(error) }],
    };
  }
}
