import { ConfiguredStage } from './interfaces/configured-stage';
import { InitialStage } from './interfaces/initial-stage';
import { SharePointRequest } from './request';

/**
 * Main SharePoint API wrapper for interacting with site or admin endpoints.
 * Every call to `api()` or `adminApi()` starts a new, independent request.
 */
export class MicrosoftSharePointWrapper implements InitialStage {
  /**
   * Creates a new SharePoint wrapper instance.
   * @param siteHostname The hostname of the SharePoint site (e.g., 'mytenant.sharepoint.com')
   * @param headers Default headers to use for requests
   */
  constructor(
    private readonly siteHostname: string,
    private readonly headers: any
  ) {}

  /**
   * Start a request for a specific SharePoint site endpoint.
   * @param siteName Site name ('mysite'), a path starting with 'sites/' or
   * 'teams/' ('teams/myteam'), or '' for the root site
   * @param endpoint API endpoint path (relative)
   */
  api(siteName: string, endpoint: string): ConfiguredStage {
    const site = siteName.replace(/^\/+|\/+$/g, '');
    let path = '';
    if (site) path = /^(sites|teams)\//i.test(site) ? `/${site}` : `/sites/${site}`;

    return new SharePointRequest(
      `https://${this.siteHostname}${path}`,
      endpoint,
      this.headers
    );
  }

  /**
   * Start a request for SharePoint admin endpoints.
   * @param endpoint Admin endpoint path
   */
  adminApi(endpoint: string): ConfiguredStage {
    // contoso.sharepoint.com -> contoso-admin.sharepoint.com (any cloud suffix)
    const adminHostname = this.siteHostname.replace(/^[^.]+/, '$&-admin');
    return new SharePointRequest(`https://${adminHostname}`, endpoint, this.headers);
  }
}
