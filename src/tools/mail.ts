import { z } from "zod";
import fs from "fs";
import path from "path";
import { ResponseType, type Client } from "@microsoft/microsoft-graph-client";
import { getGraphClient } from "../graphClient.js";
import { handleGraphError } from "../utils/errors.js";
import type { SendMailPayload, MailRecipient, FileAttachment } from "../types.js";

// Graph accetta richieste fino a ~4 MB: sotto i 3 MB totali gli allegati vanno inline
// in sendMail/reply. Oltre, si passa a bozza + upload session (fino a 150 MB per file).
const INLINE_TOTAL_LIMIT_BYTES = 3 * 1024 * 1024; // 3 MB
const MAX_FILE_BYTES = 150 * 1024 * 1024; // 150 MB, limite Graph per allegato
// I chunk dell'upload session devono essere multipli di 320 KiB e < 60 MiB.
const UPLOAD_CHUNK_BYTES = 320 * 1024 * 10; // 3.125 MiB
// Lo scope per creare bozze e upload session; richiesto solo quando serve.
const LARGE_ATTACHMENT_SCOPES = ["Mail.ReadWrite"];

function guessContentType(filename: string): string {
  const ext = path.extname(filename).toLowerCase();
  const map: Record<string, string> = {
    ".pdf": "application/pdf",
    ".p7m": "application/pkcs7-mime",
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
    ".7z": "application/x-7z-compressed",
    ".eml": "message/rfc822",
    ".png": "image/png",
    ".jpg": "image/jpeg",
    ".jpeg": "image/jpeg",
    ".gif": "image/gif",
    ".svg": "image/svg+xml",
    ".mp4": "video/mp4",
  };
  return map[ext] ?? "application/octet-stream";
}

interface LocalFile {
  path: string;
  name: string;
  size: number;
  contentType: string;
}

/** Verifica che ogni path esista, sia un file e stia nei limiti Graph. */
function inspectFiles(paths: string[]): LocalFile[] {
  return paths.map((p) => {
    if (!path.isAbsolute(p)) {
      throw new Error(`Il percorso dell'allegato deve essere assoluto: ${p}`);
    }
    if (!fs.existsSync(p)) {
      throw new Error(`File allegato non trovato: ${p}`);
    }
    const stat = fs.statSync(p);
    if (!stat.isFile()) {
      throw new Error(`Il percorso indicato non è un file: ${p}`);
    }
    if (stat.size > MAX_FILE_BYTES) {
      throw new Error(
        `Allegato troppo grande: ${p} (${(stat.size / 1024 / 1024).toFixed(1)} MB). Limite Graph: 150 MB per file.`
      );
    }
    return { path: p, name: path.basename(p), size: stat.size, contentType: guessContentType(p) };
  });
}

function toFileAttachment(f: LocalFile): FileAttachment {
  return {
    "@odata.type": "#microsoft.graph.fileAttachment",
    name: f.name,
    contentType: f.contentType,
    contentBytes: fs.readFileSync(f.path).toString("base64"),
  };
}

function fitsInline(files: LocalFile[]): boolean {
  return files.reduce((sum, f) => sum + f.size, 0) <= INLINE_TOTAL_LIMIT_BYTES;
}

/** Carica un file su una bozza tramite createUploadSession, a chunk. */
async function uploadLargeAttachment(client: Client, draftId: string, f: LocalFile): Promise<void> {
  const session = await client
    .api(`/me/messages/${encodeURIComponent(draftId)}/attachments/createUploadSession`)
    .post({
      AttachmentItem: {
        attachmentType: "file",
        name: f.name,
        size: f.size,
        contentType: f.contentType,
      },
    });
  const uploadUrl: string = session.uploadUrl;

  const fd = fs.openSync(f.path, "r");
  try {
    let offset = 0;
    while (offset < f.size) {
      const length = Math.min(UPLOAD_CHUNK_BYTES, f.size - offset);
      const chunk = Buffer.alloc(length);
      fs.readSync(fd, chunk, 0, length, offset);
      // L'uploadUrl è pre-autenticato: niente header Authorization.
      const res = await fetch(uploadUrl, {
        method: "PUT",
        headers: {
          "Content-Type": "application/octet-stream",
          "Content-Length": String(length),
          "Content-Range": `bytes ${offset}-${offset + length - 1}/${f.size}`,
        },
        body: chunk,
      });
      if (!res.ok) {
        const detail = await res.text().catch(() => "");
        throw new Error(
          `Upload di "${f.name}" fallito al byte ${offset} (HTTP ${res.status}). ${detail}`.trim()
        );
      }
      offset += length;
    }
  } finally {
    fs.closeSync(fd);
  }
}

/** Aggiunge gli allegati a una bozza: piccoli via POST, grandi via upload session. */
async function attachToDraft(client: Client, draftId: string, files: LocalFile[]): Promise<void> {
  for (const f of files) {
    if (f.size <= INLINE_TOTAL_LIMIT_BYTES) {
      await client.api(`/me/messages/${encodeURIComponent(draftId)}/attachments`).post(toFileAttachment(f));
    } else {
      await uploadLargeAttachment(client, draftId, f);
    }
  }
}

/** Allega i file a una bozza e la invia; se qualcosa va storto, elimina la bozza. */
async function attachAndSendDraft(client: Client, draftId: string, files: LocalFile[]): Promise<void> {
  try {
    await attachToDraft(client, draftId, files);
    await client.api(`/me/messages/${encodeURIComponent(draftId)}/send`).post({});
  } catch (err) {
    await client
      .api(`/me/messages/${encodeURIComponent(draftId)}`)
      .delete()
      .catch(() => undefined);
    throw err;
  }
}

function sanitizeFileName(name: string): string {
  const cleaned = name.replace(/[<>:"/\\|?*\x00-\x1f]/g, "_").trim();
  return cleaned.length > 0 ? cleaned : "allegato";
}


// ── Schemas ──────────────────────────────────────────────

const AttachmentsSchema = z
  .array(z.string().min(1))
  .optional()
  .describe(
    "Lista di percorsi assoluti a file locali da allegare. Fino a 3 MB totali vanno inline; " +
      "oltre, il server usa bozza + upload session (max 150 MB per file, richiede lo scope Mail.ReadWrite)."
  );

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
    attachments: AttachmentsSchema,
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
    attachments: AttachmentsSchema,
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
      .describe(
        "Casella delegata/condivisa (es. df@dfsolutions.it). Obbligatoria se il messaggio non è nella casella dell'utente autenticato, altrimenti Graph risponde 404"
      ),
  })
  .strict();

export type GetAttachmentsInput = z.infer<typeof GetAttachmentsInputSchema>;

// ── Helpers ──────────────────────────────────────────────

function toRecipients(emails: string | string[]): MailRecipient[] {
  const list = Array.isArray(emails) ? emails : [emails];
  return list.map((addr) => ({ emailAddress: { address: addr } }));
}

function describeFiles(files: LocalFile[]): string {
  return files.map((f) => `${f.name} (${(f.size / 1024 / 1024).toFixed(2)} MB)`).join(", ");
}

type ToolResult = {
  content: Array<{ type: "text"; text: string }>;
  structuredContent?: Record<string, unknown>;
};

// ── Handlers ─────────────────────────────────────────────

export async function handleSendMail(params: SendMailInput): Promise<ToolResult> {
  try {
    // Verifica i file prima di qualsiasi chiamata a Graph.
    const files = params.attachments?.length ? inspectFiles(params.attachments) : [];
    const inline = fitsInline(files);

    const message: SendMailPayload["message"] = {
      subject: params.subject,
      body: {
        contentType: params.content_type,
        content: params.body,
      },
      toRecipients: toRecipients(params.to),
      ...(params.cc ? { ccRecipients: toRecipients(params.cc) } : {}),
    };

    if (inline) {
      const client = await getGraphClient();
      if (files.length > 0) message.attachments = files.map(toFileAttachment);
      await client.api("/me/sendMail").post({ message } satisfies SendMailPayload);
    } else {
      const client = await getGraphClient(LARGE_ATTACHMENT_SCOPES);
      const draft = await client.api("/me/messages").post(message);
      await attachAndSendDraft(client, draft.id, files);
    }

    const recipients = Array.isArray(params.to) ? params.to.join(", ") : params.to;
    const attachmentSuffix = files.length > 0 ? ` con ${files.length} allegato/i: ${describeFiles(files)}` : "";

    return {
      content: [
        {
          type: "text" as const,
          text: `Mail inviata con successo a ${recipients} — oggetto: "${params.subject}"${attachmentSuffix}`,
        },
      ],
      structuredContent: {
        status: "sent",
        to: recipients,
        subject: params.subject,
        attachments: files.map((f) => ({ name: f.name, size: f.size })),
        method: inline ? "sendMail" : "draft+uploadSession",
      },
    };
  } catch (error) {
    return {
      content: [{ type: "text" as const, text: handleGraphError(error) }],
    };
  }
}

export async function handleReplyMail(params: ReplyMailInput): Promise<ToolResult> {
  try {
    const files = params.attachments?.length ? inspectFiles(params.attachments) : [];
    const inline = fitsInline(files);
    const id = encodeURIComponent(params.message_id);
    const verb = params.reply_all ? "replyAll" : "reply";

    if (inline) {
      const client = await getGraphClient();
      await client.api(`/me/messages/${id}/${verb}`).post({
        comment: params.body,
        ...(files.length > 0 ? { message: { attachments: files.map(toFileAttachment) } } : {}),
      });
    } else {
      // createReply/createReplyAll crea una bozza di risposta con il thread citato.
      const client = await getGraphClient(LARGE_ATTACHMENT_SCOPES);
      const createVerb = params.reply_all ? "createReplyAll" : "createReply";
      const draft = await client.api(`/me/messages/${id}/${createVerb}`).post({ comment: params.body });
      await attachAndSendDraft(client, draft.id, files);
    }

    const action = params.reply_all ? "Risposta a tutti" : "Risposta";
    const attachmentSuffix = files.length > 0 ? ` con ${files.length} allegato/i: ${describeFiles(files)}` : "";

    return {
      content: [
        {
          type: "text" as const,
          text: `${action} inviata con successo al messaggio ${params.message_id}${attachmentSuffix}`,
        },
      ],
      structuredContent: {
        status: "replied",
        message_id: params.message_id,
        reply_all: params.reply_all,
        attachments: files.map((f) => ({ name: f.name, size: f.size })),
        method: inline ? verb : "draft+uploadSession",
      },
    };
  } catch (error) {
    return {
      content: [{ type: "text" as const, text: handleGraphError(error) }],
    };
  }
}

// Sopra questa soglia il contenuto si scarica in streaming da /$value invece che via contentBytes.
const CONTENT_BYTES_LIMIT = 4 * 1024 * 1024; // 4 MB

export async function handleGetAttachments(params: GetAttachmentsInput): Promise<ToolResult> {
  try {
    const client = await getGraphClient();

    const base = params.mailbox
      ? `/users/${encodeURIComponent(params.mailbox)}/messages/${encodeURIComponent(params.message_id)}/attachments`
      : `/me/messages/${encodeURIComponent(params.message_id)}/attachments`;

    // Solo metadati: il contenuto si scarica allegato per allegato.
    const response = await client.api(base).select("id,name,contentType,size,isInline").get();

    const attachments = response.value as Array<{
      id: string;
      name: string;
      contentType: string;
      size: number;
      isInline?: boolean;
      "@odata.type": string;
    }>;

    if (!attachments || attachments.length === 0) {
      return {
        content: [{ type: "text" as const, text: "Nessun allegato trovato per questo messaggio." }],
      };
    }

    const saveDir = params.save_to ?? ".";
    if (!fs.existsSync(saveDir)) {
      fs.mkdirSync(saveDir, { recursive: true });
    }

    const savedFiles: Array<{ name: string; path: string; size: number; contentType: string; via: string }> = [];
    const skipped: string[] = [];

    for (const att of attachments) {
      if (att["@odata.type"] !== "#microsoft.graph.fileAttachment") {
        skipped.push(`${att.name} (${att["@odata.type"].replace("#microsoft.graph.", "")})`);
        continue;
      }

      const attUrl = `${base}/${encodeURIComponent(att.id)}`;
      let buffer: Buffer;
      let via: string;
      if (att.size > CONTENT_BYTES_LIMIT) {
        const data: ArrayBuffer = await client.api(`${attUrl}/$value`).responseType(ResponseType.ARRAYBUFFER).get();
        buffer = Buffer.from(data);
        via = "$value";
      } else {
        const full = await client.api(attUrl).get();
        buffer = Buffer.from(full.contentBytes ?? "", "base64");
        via = "contentBytes";
      }

      const filePath = path.join(saveDir, sanitizeFileName(att.name));
      fs.writeFileSync(filePath, buffer);
      savedFiles.push({ name: att.name, path: filePath, size: buffer.length, contentType: att.contentType, via });
    }

    if (savedFiles.length === 0) {
      return {
        content: [
          {
            type: "text" as const,
            text: `Trovati ${attachments.length} allegati ma nessuno è un file scaricabile: ${skipped.join(", ")}.`,
          },
        ],
      };
    }

    const fileList = savedFiles
      .map((f) => `- ${f.name} (${(f.size / 1024).toFixed(1)} KB) → ${f.path}`)
      .join("\n");
    const skippedNote = skipped.length > 0 ? `\nSaltati (non file): ${skipped.join(", ")}` : "";

    return {
      content: [
        {
          type: "text" as const,
          text: `${savedFiles.length} allegato/i scaricato/i:\n${fileList}${skippedNote}`,
        },
      ],
      structuredContent: {
        status: "downloaded",
        message_id: params.message_id,
        mailbox: params.mailbox ?? null,
        attachments: savedFiles,
        skipped,
      },
    };
  } catch (error) {
    let text = handleGraphError(error);
    if (!params.mailbox && (error as { statusCode?: number }).statusCode === 404) {
      text +=
        " Se il messaggio è in una casella condivisa o delegata (es. trovato con m365_search_shared_mail), ripeti indicando il parametro mailbox.";
    }
    return {
      content: [{ type: "text" as const, text }],
    };
  }
}
