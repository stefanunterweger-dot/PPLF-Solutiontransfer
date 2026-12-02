import { AadHttpClient, HttpClientResponse } from '@microsoft/sp-http';
import { MAX_RETRIES, retryDelayMs, shouldRetry } from './throttle';

export class ApiError extends Error {
  public readonly status: number;
  public readonly code?: string;

  constructor(message: string, status: number, code?: string) {
    super(message);
    // Target es5: super() liefert ein Objekt mit Error.prototype – ohne diese Zeile wäre `instanceof ApiError` immer false
    Object.setPrototypeOf(this, ApiError.prototype);
    this.name = 'ApiError';
    this.status = status;
    this.code = code;
  }
}

/** Robuste Erkennung (auch falls ein Objekt aus einem anderen Bundle stammt). */
export function isApiError(e: unknown): e is ApiError {
  return !!e && typeof (e as ApiError).status === 'number' && typeof (e as ApiError).message === 'string';
}

interface IErrorBody {
  error?: { message?: string; code?: string } | string;
  message?: string;
  Message?: string;
}

/** Liest eine Fehlermeldung aus Dataverse-/BAP-/SharePoint-Antworten. */
export async function toApiError(response: HttpClientResponse): Promise<ApiError> {
  let message = `${response.status} ${response.statusText}`;
  let code: string | undefined;
  try {
    const text = await response.text();
    if (text) {
      try {
        const body = JSON.parse(text) as IErrorBody;
        if (typeof body.error === 'string') {
          message = body.error;
        } else if (body.error?.message) {
          message = body.error.message;
          code = body.error.code;
        } else if (body.message || body.Message) {
          message = (body.message || body.Message) as string;
        }
      } catch {
        message = text.substring(0, 500);
      }
    }
  } catch {
    // ignorieren – Statuszeile reicht
  }
  if (response.status === 401 || response.status === 403) {
    message = `Keine Berechtigung (${response.status}): ${message}`;
  }
  return new ApiError(message, response.status, code);
}

export const ODATA_HEADERS: Record<string, string> = {
  'Accept': 'application/json',
  'Content-Type': 'application/json; charset=utf-8',
  'OData-MaxVersion': '4.0',
  'OData-Version': '4.0'
};

export function delay(ms: number): Promise<void> {
  return new Promise(resolve => setTimeout(resolve, ms));
}

export async function requestJson<T>(
  client: AadHttpClient,
  method: 'GET' | 'POST' | 'PATCH' | 'DELETE',
  url: string,
  body?: unknown,
  extraHeaders?: Record<string, string>
): Promise<T> {
  const headers: Record<string, string> = { ...ODATA_HEADERS, ...(extraHeaders || {}) };
  const payload = body === undefined ? undefined : JSON.stringify(body);
  let response: HttpClientResponse;
  for (let attempt = 0; ; attempt++) {
    response = await client.fetch(url, AadHttpClient.configurations.v1, { method, headers, body: payload });
    // Gedrosselt oder kurz nicht erreichbar: warten (Retry-After des Dienstes beachten) und wiederholen
    if (response.ok || attempt >= MAX_RETRIES || !shouldRetry(response.status, method)) {
      break;
    }
    let retryAfter: string | undefined;
    try {
      retryAfter = response.headers.get('Retry-After') || undefined;
    } catch {
      retryAfter = undefined;
    }
    await delay(retryDelayMs(attempt + 1, retryAfter));
  }
  if (!response.ok) {
    throw await toApiError(response);
  }
  if (response.status === 204) {
    return undefined as unknown as T;
  }
  const text = await response.text();
  return (text ? JSON.parse(text) : undefined) as T;
}

/** Teilt ein Array in Blöcke (für OR-Filter mit vielen IDs). */
export function chunk<T>(items: T[], size: number): T[][] {
  const result: T[][] = [];
  for (let i = 0; i < items.length; i += size) {
    result.push(items.slice(i, i + size));
  }
  return result;
}

export function odataString(value: string): string {
  return `'${value.replace(/'/g, "''")}'`;
}
