import type { gmail_v1 } from "googleapis";

export function header(msg: gmail_v1.Schema$Message, name: string): string {
  const h = msg.payload?.headers?.find((x) => x.name?.toLowerCase() === name.toLowerCase());
  return h?.value ?? "";
}

function decode(data?: string | null): string {
  if (!data) return "";
  return Buffer.from(data.replace(/-/g, "+").replace(/_/g, "/"), "base64").toString("utf8");
}

function stripHtml(html: string): string {
  return html
    .replace(/<(style|script)[\s\S]*?<\/\1>/gi, "")
    .replace(/<br\s*\/?>/gi, "\n")
    .replace(/<\/p>/gi, "\n")
    .replace(/<[^>]+>/g, "")
    .replace(/&nbsp;/g, " ")
    .replace(/&amp;/g, "&")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/\n{3,}/g, "\n\n")
    .trim();
}

export function bodyText(part?: gmail_v1.Schema$MessagePart, max = 30000, offset = 0): string {
  if (!part) return "";
  const plain: string[] = [];
  const html: string[] = [];
  const walk = (p: gmail_v1.Schema$MessagePart) => {
    if (p.mimeType === "text/plain" && p.body?.data) plain.push(decode(p.body.data));
    else if (p.mimeType === "text/html" && p.body?.data) html.push(decode(p.body.data));
    p.parts?.forEach(walk);
  };
  walk(part);
  const text = plain.length ? plain.join("\n") : stripHtml(html.join("\n"));
  const end = offset + max;
  const slice = text.slice(offset, end);
  const head = offset > 0 ? `[continuing from character ${offset} of ${text.length}]\n` : "";
  return end < text.length
    ? `${head}${slice}\n[truncated: showing characters ${offset}-${end} of ${text.length}; call again with offset=${end} to continue, or a larger maxChars]`
    : head + slice;
}

/** Build a base64url RFC 2822 message. Rejects header injection via CR/LF. */
export function buildRaw(opts: {
  from: string;
  to: string;
  cc?: string;
  subject: string;
  body: string;
  inReplyTo?: string;
  references?: string;
}): string {
  for (const v of [opts.from, opts.to, opts.cc ?? "", opts.subject, opts.inReplyTo ?? "", opts.references ?? ""]) {
    if (/[\r\n]/.test(v)) throw new Error("Header values must not contain line breaks");
  }
  const subject = /^[\x20-\x7e]*$/.test(opts.subject)
    ? opts.subject
    : `=?UTF-8?B?${Buffer.from(opts.subject, "utf8").toString("base64")}?=`;
  const lines = [
    `From: ${opts.from}`,
    `To: ${opts.to}`,
    ...(opts.cc ? [`Cc: ${opts.cc}`] : []),
    `Subject: ${subject}`,
    ...(opts.inReplyTo ? [`In-Reply-To: ${opts.inReplyTo}`] : []),
    ...(opts.references ? [`References: ${opts.references}`] : []),
    "MIME-Version: 1.0",
    'Content-Type: text/plain; charset="UTF-8"',
    "Content-Transfer-Encoding: base64",
    "",
    Buffer.from(opts.body, "utf8").toString("base64"),
  ];
  return Buffer.from(lines.join("\r\n"), "utf8")
    .toString("base64")
    .replace(/\+/g, "-")
    .replace(/\//g, "_")
    .replace(/=+$/, "");
}

/** Link that opens a thread in Gmail under the right account.
 * Gmail's web UI addresses threads by the decimal form of the API's hex thread id ("thread-f:<decimal>"). */
export function mailLink(email: string, threadId?: string | null): string | undefined {
  if (!threadId || !/^[0-9a-f]+$/i.test(threadId)) return undefined;
  const decimal = BigInt("0x" + threadId).toString();
  return `https://mail.google.com/mail/?authuser=${encodeURIComponent(email)}#all/thread-f:${decimal}`;
}
