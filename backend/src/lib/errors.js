// Typed API errors. Thrown anywhere in the request pipeline and translated
// into a consistent JSON envelope by the central error handler.

export class ApiError extends Error {
  constructor(status, code, message, details) {
    super(message);
    this.name = 'ApiError';
    this.status = status;
    this.code = code;
    this.details = details;
  }

  toJSON() {
    const body = { error: { code: this.code, message: this.message } };
    if (this.details !== undefined) body.error.details = this.details;
    return body;
  }
}

export const badRequest = (message, details) =>
  new ApiError(400, 'bad_request', message, details);

export const unauthorized = (message = 'Authentication required') =>
  new ApiError(401, 'unauthorized', message);

export const forbidden = (message = 'Not allowed') =>
  new ApiError(403, 'forbidden', message);

export const notFound = (message = 'Resource not found') =>
  new ApiError(404, 'not_found', message);

export const conflict = (message, details) =>
  new ApiError(409, 'conflict', message, details);

export const validationError = (details) =>
  new ApiError(422, 'validation_failed', 'One or more fields are invalid', details);
