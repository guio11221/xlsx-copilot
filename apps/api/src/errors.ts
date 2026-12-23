import type { Problem } from "@xlsx-copilot/core";

export type ErrorCode =
  | "INVALID_DOCUMENT"
  | "INVALID_REQUEST"
  | "INVALID_FILE"
  | "UNAUTHORIZED"
  | "NOT_FOUND"
  | "BUSY"
  | "TIMEOUT"
  | "TOO_LARGE"
  | "INTERNAL";

/** Erro que vira resposta. Todas as falhas da API têm este mesmo formato. */
export class ApiError extends Error {
  readonly status: number;
  readonly code: ErrorCode;
  readonly details: { problems?: Problem[]; truncated?: boolean };

  constructor(status: number, code: ErrorCode, message: string, details: ApiError["details"] = {}) {
    super(message);
    this.status = status;
    this.code = code;
    this.details = details;
  }

  toBody(): object {
    return { error: { code: this.code, message: this.message }, ...this.details };
  }
}
