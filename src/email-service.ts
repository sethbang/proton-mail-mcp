import { randomUUID } from "node:crypto";
import nodemailer from "nodemailer";
import type { ConnectionOptions } from "node:tls";
import MailComposer from "nodemailer/lib/mail-composer/index.js";
import type SMTPTransport from "nodemailer/lib/smtp-transport/index.js";
import { sanitizeFromName, sanitizeFilename, tagMailError } from "./validation.js";
import type { MailErrorContext } from "./validation.js";

/**
 * Interface for email configuration
 */
export interface EmailConfig {
  host: string;
  port: number;
  secure: boolean;
  auth: {
    user: string;
    pass: string;
  };
  debug?: boolean;
  connectionTimeout?: number;
  greetingTimeout?: number;
  socketTimeout?: number;
  tls?: ConnectionOptions;
}

/**
 * Interface for email message
 */
export interface EmailAttachment {
  filename: string;
  content: string; // base64-encoded
  /** MIME type; when absent, nodemailer infers it from the filename. */
  contentType?: string;
}

export interface EmailMessage {
  to: string;
  subject: string;
  body: string;
  isHtml?: boolean;
  cc?: string;
  bcc?: string;
  replyTo?: string;
  fromName?: string;
  inReplyTo?: string;
  references?: string | string[];
  /** Message-ID to send with; generated when absent (see sendEmail). */
  messageId?: string;
  attachments?: EmailAttachment[];
}

/**
 * Strip HTML tags and decode common entities to produce a plaintext fallback.
 */
function stripHtml(html: string): string {
  return html
    .replace(/<br\s*\/?>/gi, "\n")
    .replace(/<\/p>/gi, "\n\n")
    .replace(/<[^>]+>/g, "")
    .replace(/&nbsp;/g, " ")
    .replace(/&amp;/g, "&")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/\n{3,}/g, "\n\n")
    .trim();
}

/**
 * Email service for sending emails via SMTP
 */
export class EmailService {
  private transporter: nodemailer.Transporter;
  private fromEmail: string;
  private debug: boolean;
  private context: MailErrorContext;
  private secure: boolean;

  /**
   * Create a new EmailService instance
   * @param config SMTP configuration
   */
  constructor(config: EmailConfig) {
    this.debug = config.debug || false;

    if (this.debug) {
      console.error("[Setup] Initializing email service...");
    }

    this.fromEmail = config.auth.user;
    this.context = { service: "SMTP", host: config.host, port: config.port };
    this.secure = config.secure;
    this.transporter = nodemailer.createTransport({
      host: config.host,
      port: config.port,
      secure: config.secure,
      auth: {
        user: config.auth.user,
        pass: config.auth.pass,
      },
      connectionTimeout: config.connectionTimeout ?? 30_000,
      greetingTimeout: config.greetingTimeout ?? 30_000,
      socketTimeout: config.socketTimeout ?? 60_000,
      tls: config.tls,
      // Without SSL, insist on STARTTLS before AUTH: nodemailer otherwise
      // authenticates in the clear when it isn't offered. 1025, Bridge's SMTP
      // port, is also the default of local mail catchers (Mailpit, MailHog),
      // which would otherwise be handed the Bridge password. Bridge and
      // smtp.protonmail.ch always offer STARTTLS.
      requireTLS: !config.secure,
    });
  }

  /**
   * Flag a TLS failure on a plaintext port as a failed STARTTLS. With
   * requireTLS, nodemailer issues STARTTLS even when the server doesn't offer
   * it and reports the result as a generic TLS record error ("wrong version
   * number"), which would otherwise read as a wrong *_SECURE setting.
   */
  private markStartTls(error: unknown): unknown {
    const e = error as { message?: string; code?: string; startTlsRequired?: boolean };
    const tlsRecordFailure = /wrong version number|ssl routines|before secure TLS|initiating TLS|STARTTLS/i.test(
      e?.message ?? "",
    );
    const certificate = /certificate|self[- ]signed|altnames/i.test(e?.message ?? "");
    if (!this.secure && e && typeof e === "object" && tlsRecordFailure && !certificate) e.startTlsRequired = true;
    return error;
  }

  /**
   * Build the nodemailer message options from an EmailMessage. Shared by
   * sendEmail() (via transporter.sendMail) and buildRawMessage() (via
   * MailComposer) so the From construction, HTML/plaintext fallback, threading
   * headers, and attachment decoding stay identical across the send and
   * draft-APPEND paths.
   */
  private buildMessageOptions(message: EmailMessage) {
    const safeName = message.fromName ? sanitizeFromName(message.fromName) : "";
    const from = safeName ? `"${safeName}" <${this.fromEmail}>` : this.fromEmail;
    return {
      from,
      messageId: message.messageId,
      to: message.to,
      cc: message.cc,
      bcc: message.bcc,
      replyTo: message.replyTo,
      subject: message.subject,
      text: message.isHtml ? stripHtml(message.body) : message.body,
      html: message.isHtml ? message.body : undefined,
      inReplyTo: message.inReplyTo,
      references: message.references,
      attachments: message.attachments?.map((a) => ({
        filename: sanitizeFilename(a.filename),
        content: Buffer.from(a.content, "base64"),
        contentType: a.contentType,
      })),
    };
  }

  /**
   * Send an email
   * @param message Email message to send
   * @returns Promise resolving to the nodemailer send info
   */
  async sendEmail(message: EmailMessage): Promise<SMTPTransport.SentMessageInfo> {
    if (this.debug) {
      console.error(`[Email] Sending email to: ${message.to}`);
    }

    // Our own Message-ID, so a failed send can be traced: Bridge saves a
    // draft before sending and keeps it when the send fails (QA 2026-11-27).
    message = {
      ...message,
      messageId: message.messageId ?? `<${randomUUID()}@${this.fromEmail.split("@")[1] ?? "localhost"}>`,
    };
    try {
      const info = await this.transporter.sendMail(this.buildMessageOptions(message));

      if (this.debug) {
        console.error(`[Email] Email sent successfully: ${info.messageId}`);
      }
      return info;
    } catch (error) {
      // Error is logged here for diagnostics; caller (index.ts) sanitizes before returning to MCP client
      console.error(`[Error] Failed to send email: ${error instanceof Error ? error.message : String(error)}`);
      if (error && typeof error === "object")
        (error as { attemptedMessageId?: string }).attemptedMessageId = message.messageId;
      throw tagMailError(this.markStartTls(error), this.context);
    }
  }

  /**
   * Build a raw RFC 5322 message without sending it.
   * Used for IMAP APPEND (e.g. saving drafts).
   */
  async buildRawMessage(message: EmailMessage, options: { keepBcc?: boolean } = {}): Promise<Buffer> {
    const node = new MailComposer(this.buildMessageOptions(message)).compile();
    // Drafts keep their Bcc header so the recipients are still there when the
    // draft is sent; MailComposer drops it by default, as it should for mail
    // on the wire.
    if (options.keepBcc) node.keepBcc = true;
    return node.build();
  }

  /**
   * Send an already-built message (a saved draft) to the given envelope
   * recipients. The caller removes any Bcc header first: the source goes out
   * exactly as given.
   */
  async sendRaw(source: Buffer, recipients: string[]): Promise<SMTPTransport.SentMessageInfo> {
    try {
      return await this.transporter.sendMail({ envelope: { from: this.fromEmail, to: recipients }, raw: source });
    } catch (error) {
      console.error(`[Error] Failed to send draft: ${error instanceof Error ? error.message : String(error)}`);
      throw tagMailError(this.markStartTls(error), this.context);
    }
  }

  /**
   * Verify SMTP connection
   */
  async verifyConnection(): Promise<void> {
    if (this.debug) {
      console.error("[Setup] Verifying SMTP connection...");
    }

    try {
      await this.transporter.verify();
      if (this.debug) {
        console.error("[Setup] SMTP connection verified successfully");
      }
    } catch (error) {
      console.error(
        `[Error] SMTP connection verification failed: ${error instanceof Error ? error.message : String(error)}`,
      );
      throw tagMailError(this.markStartTls(error), this.context);
    }
  }
}
