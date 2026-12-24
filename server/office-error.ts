const STATUS = {
  invalid_request: 400,
  unauthorized: 401,
  not_found: 404,
  too_large: 413,
  wrong_file_type: 415,
  unreadable_file: 422,
  unknown_job: 422,
  no_report: 422,
  unreliable_report: 422,
  no_linked_figures: 422,
  too_complex: 422,
  internal: 500,
  access_not_configured: 503,
  busy: 503,
} as const;

export type ErrorCode = keyof typeof STATUS;

/** A failure whose message is written for the person who called the API. */
export class OfficeError extends Error {
  readonly code: ErrorCode;

  constructor(code: ErrorCode, message: string) {
    super(message);
    this.code = code;
  }

  get status() {
    return STATUS[this.code];
  }
}
