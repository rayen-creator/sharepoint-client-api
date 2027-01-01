import { ConfiguredStage } from './interfaces/configured-stage';
import { HttpMethod } from './enums/http-method';
import { describeError, mergeHeaders, send } from './http';
import { SharePointResponseType } from './interfaces/response-type';

/**
 * A single SharePoint request. Each instance owns its query, headers and error
 * handling, so requests can be built and executed concurrently.
 */
export class SharePointRequest implements ConfiguredStage {
  private tempHeaders: Record<string, any> = {};
  private shouldIgnoreErrors = false;
  private queryParams: Record<string, string> = {};
  private responseType?: SharePointResponseType;

  /**
   * @param baseUrl URL of the site or admin host, without a trailing slash
   * @param endpoint API endpoint path, relative to `_api`
   * @param headers Default headers for the request
   */
  constructor(
    private readonly baseUrl: string,
    private readonly endpoint: string,
    private readonly headers: Record<string, any>
  ) {}

  /**
   * Override or add temporary headers for this request.
   * @param overrides Headers to merge with default headers
   */
  setHeaders(overrides: Record<string, any>): ConfiguredStage {
    this.tempHeaders = overrides;
    return this;
  }

  /**
   * Ignore errors for this request and return null instead of throwing.
   */
  ignore(): ConfiguredStage {
    this.shouldIgnoreErrors = true;
    return this;
  }

  // -----------------------
  //   Query builder helpers
  // -----------------------

  /**
   * Select specific fields from the response.
   * @param fields Field names to select
   */
  select(fields: string | string[]): ConfiguredStage {
    const value = Array.isArray(fields) ? fields.join(',') : fields;
    this.queryParams['$select'] = value;
    return this;
  }

  /**
   * Filter results using an OData condition.
   * @param condition OData filter string
   */
  filter(condition: string): ConfiguredStage {
    this.queryParams['$filter'] = condition;
    return this;
  }

  /**
   * Expand related entities in the response.
   * @param fields Fields to expand
   */
  expand(fields: string | string[]): ConfiguredStage {
    const value = Array.isArray(fields) ? fields.join(',') : fields;
    this.queryParams['$expand'] = value;
    return this;
  }

  /**
   * Order results by a specific field.
   * @param field Field name to order by
   * @param ascending Whether to order ascending (default: true)
   */
  orderBy(field: string, ascending = true): ConfiguredStage {
    this.queryParams['$orderby'] = `${field} ${ascending ? 'asc' : 'desc'}`;
    return this;
  }

  /**
   * Limit the number of results returned.
   * @param count Number of items to return
   */
  top(count: number): ConfiguredStage {
    this.queryParams['$top'] = count.toString();
    return this;
  }

  /**
   * Skip a number of results.
   * @param count Number of items to skip
   */
  skip(count: number): ConfiguredStage {
    this.queryParams['$skip'] = count.toString();
    return this;
  }

  /**
   * Add raw query parameters.
   * @param params Key-value pairs to append to the query string
   */
  rawQuery(params: Record<string, any>): ConfiguredStage {
    Object.entries(params).forEach(([key, value]) => {
      this.queryParams[key] = String(value);
    });
    return this;
  }

  /**
   * Set how the response body is returned. By default JSON is parsed and
   * anything else is returned as text.
   * @param type Response type (e.g., 'arraybuffer' for file downloads)
   */
  setResponseType(type?: SharePointResponseType): ConfiguredStage {
    this.responseType = type;
    return this;
  }

  // -----------------------
  // Internal helpers
  // -----------------------

  /**
   * Get the request digest for write requests. Digests are site-specific.
   * Only an overridden Authorization is forwarded: other overrides (Accept,
   * IF-MATCH, ...) are meant for the actual request.
   */
  private async getRequestDigest(): Promise<string> {
    const authorization = Object.entries(this.tempHeaders).filter(
      ([name]) => name.toLowerCase() === 'authorization'
    );
    const data = await send(`${this.baseUrl}/_api/contextinfo`, {
      method: HttpMethod.POST,
      repeatable: true,
      headers: mergeHeaders(this.headers, Object.fromEntries(authorization)),
    });
    return data.d.GetContextWebInformation.FormDigestValue;
  }

  /** Build an encoded query string, keeping the literal `$` of OData options */
  private buildQueryString(): string {
    const entries = Object.entries(this.queryParams);
    if (entries.length === 0) return '';
    const query = entries
      .map(
        ([key, value]) =>
          `${encodeURIComponent(key).replace(/%24/g, '$')}=${encodeURIComponent(value)}`
      )
      .join('&');
    return `?${query}`;
  }

  /**
   * Execute a request with the given HTTP method and optional data.
   * @param method HTTP method
   * @param data Optional request body
   */
  private async makeRequest(method: HttpMethod, data?: any) {
    const url = `${this.baseUrl}/_api/${this.endpoint.replace(/^\/+/, '')}${this.buildQueryString()}`;

    try {
      const headers = mergeHeaders(this.headers, this.tempHeaders);
      if (method !== HttpMethod.GET) {
        headers.set('X-RequestDigest', await this.getRequestDigest());
      }

      return await send(url, {
        method,
        headers,
        body: method !== HttpMethod.GET ? JSON.stringify(data) : undefined,
        responseType: this.responseType,
      });
    } catch (error: any) {
      const { status, data: errorData, message: reason } = describeError(error);
      const spError = errorData?.error;
      const message =
        spError?.message?.value || reason || 'Unknown SharePoint API error';

      if (this.shouldIgnoreErrors) {
        console.warn(
          `Ignoring SP error for: ${method} ${this.endpoint}` +
            (spError?.code ? ` (Code: ${spError.code})` : '') +
            ` - ${message}`
        );
        return null;
      }

      const cleanMessage =
        `Microsoft SharePoint API Error at: ${method} ${this.endpoint}` +
        (status ? ` (Status: ${status})` : '') +
        (spError?.code ? ` (Code: ${spError.code})` : '') +
        ` - ${message}`;

      throw new Error(cleanMessage);
    }
  }

  // -----------------------
  //   HTTP request methods
  // -----------------------

  /** Execute a GET request */
  async get() {
    return await this.makeRequest(HttpMethod.GET);
  }

  /** Execute a POST request */
  async post(data: any) {
    return await this.makeRequest(HttpMethod.POST, data);
  }

  /** Execute a PUT request */
  async put(data: Record<string, any>) {
    return await this.makeRequest(HttpMethod.PUT, data);
  }

  /** Execute a PATCH request */
  async patch(data: Record<string, any>) {
    return await this.makeRequest(HttpMethod.PATCH, data);
  }

  /** Execute a DELETE request */
  async delete() {
    return await this.makeRequest(HttpMethod.DELETE);
  }
}
