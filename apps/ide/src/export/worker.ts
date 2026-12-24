import { compileDraft } from "@xlsx-copilot/core";
import { writeXlsx } from "@xlsx-copilot/writer";
import type { BuildRequest, BuiltXlsx } from "./xlsx.ts";

export type BuildReply = ({ ok: true } & BuiltXlsx) | { ok: false; message: string };

self.onmessage = async ({ data: { spec, keepsDocument } }: MessageEvent<BuildRequest>) => {
  let reply: BuildReply;
  try {
    const { workbook, hasProblems } = compileDraft(spec);
    reply = { ok: true, hasProblems, bytes: await writeXlsx(workbook, keepsDocument ? { document: spec } : {}) };
  } catch (error) {
    reply = { ok: false, message: String(error) };
  }
  self.postMessage(reply, { transfer: reply.ok ? [reply.bytes.buffer as ArrayBuffer] : [] });
};
