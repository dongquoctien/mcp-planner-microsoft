export enum PlannerErrorCode {
  UNAUTHORIZED = "UNAUTHORIZED",
  FORBIDDEN = "FORBIDDEN",
  NOT_FOUND = "NOT_FOUND",
  CONFLICT = "CONFLICT",
  RATE_LIMITED = "RATE_LIMITED",
  GRAPH_ERROR = "GRAPH_ERROR",
  VALIDATION_ERROR = "VALIDATION_ERROR",
  AUTH_REQUIRED = "AUTH_REQUIRED",
  TOKEN_EXPIRED = "TOKEN_EXPIRED",
}

export class PlannerError extends Error {
  constructor(
    public code: PlannerErrorCode,
    message: string,
    public details?: unknown
  ) {
    super(message);
    this.name = "PlannerError";
  }

  toJSON() {
    return {
      code: this.code,
      message: this.message,
      details: this.details,
    };
  }
}

export function createErrorResponse(error: unknown) {
  if (error instanceof PlannerError) {
    return {
      content: [
        {
          type: "text" as const,
          text: JSON.stringify(error.toJSON(), null, 2),
        },
      ],
      isError: true,
    };
  }

  const message = error instanceof Error ? error.message : String(error);
  return {
    content: [
      {
        type: "text" as const,
        text: JSON.stringify(
          {
            code: PlannerErrorCode.GRAPH_ERROR,
            message,
          },
          null,
          2
        ),
      },
    ],
    isError: true,
  };
}

export function handleGraphError(error: unknown): never {
  if (typeof error === "object" && error !== null) {
    const graphError = error as {
      statusCode?: number;
      code?: string;
      message?: string;
    };

    switch (graphError.statusCode) {
      case 401:
        throw new PlannerError(
          PlannerErrorCode.UNAUTHORIZED,
          "Authentication required. Please login first.",
          graphError
        );
      case 403:
        throw new PlannerError(
          PlannerErrorCode.FORBIDDEN,
          "Access denied. Check your permissions.",
          graphError
        );
      case 404:
        throw new PlannerError(
          PlannerErrorCode.NOT_FOUND,
          "Resource not found.",
          graphError
        );
      case 409:
        throw new PlannerError(
          PlannerErrorCode.CONFLICT,
          "Conflict: Resource was modified. Please retry with updated ETag.",
          graphError
        );
      case 429:
        throw new PlannerError(
          PlannerErrorCode.RATE_LIMITED,
          "Rate limited. Please wait and try again.",
          graphError
        );
    }

    throw new PlannerError(
      PlannerErrorCode.GRAPH_ERROR,
      graphError.message || "Microsoft Graph API error",
      graphError
    );
  }

  throw new PlannerError(
    PlannerErrorCode.GRAPH_ERROR,
    "Unknown error occurred",
    error
  );
}
