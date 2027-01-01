import { MicrosoftSharePointWrapper } from './client';
import { describeError, mergeHeaders, send } from './http';
import { SharePointAuthOptions } from './interfaces/sharepoint-auth-options';

/**
 * Retrieves an access token from Azure AD for SharePoint API.
 * @param options SharePoint authentication options
 * @returns Access token string
 */
async function fetchSharePointAccessToken(
  options: SharePointAuthOptions
): Promise<string> {
  const { siteHostname, tenantId, refreshToken, scope, grantType, appCredentials } =
    options;
  const tokenUrl = `https://login.microsoftonline.com/${tenantId}/oauth2/v2.0/token`;

  const body = new URLSearchParams({
    client_id: appCredentials.clientId,
    client_secret: appCredentials.clientSecret,
    refresh_token: refreshToken,
    grant_type: grantType ?? 'refresh_token',
    scope: scope ?? `https://${siteHostname}/.default`,
  });

  let accessToken: string | undefined;
  try {
    const data = await send(tokenUrl, {
      method: 'POST',
      headers: mergeHeaders({ 'Content-Type': 'application/x-www-form-urlencoded' }),
      body,
    });

    accessToken = data.access_token;
  } catch (error: any) {
    const { status, data, message: reason } = describeError(error);
    const message = data?.error_description || data?.error || reason;

    // The original error is not attached: its request contains the client secret.
    throw new Error(
      `Failed to obtain access token for SharePoint${
        status ? ` (Status: ${status})` : ''
      } - ${message}`
    );
  }

  if (!accessToken) {
    throw new Error(
      'Failed to obtain access token for SharePoint - no access_token in the response.'
    );
  }
  return accessToken;
}

/**
 * Connects to a SharePoint site using an Azure AD app and returns a wrapper instance.
 * @param options SharePoint authentication options
 * @returns MicrosoftSharePointWrapper instance
 */
export async function connectWithSharePoint(
  options: SharePointAuthOptions
): Promise<MicrosoftSharePointWrapper> {
  const accessToken = await fetchSharePointAccessToken(options);

  const sp = new MicrosoftSharePointWrapper(options.siteHostname, {
    Accept: 'application/json;odata=verbose',
    'Content-Type': 'application/json;odata=verbose',
    Authorization: `Bearer ${accessToken}`,
  });

  return sp;
}

/**
 * Example function to connect if the token is already known.
 * @param siteHostname SharePoint site hostname
 * @param accessToken Access token string
 * @returns MicrosoftSharePointWrapper instance
 */
export function connectWithToken(
  siteHostname: string,
  accessToken: string
): MicrosoftSharePointWrapper {
  return new MicrosoftSharePointWrapper(siteHostname, {
    Accept: 'application/json;odata=verbose',
    'Content-Type': 'application/json;odata=verbose',
    Authorization: `Bearer ${accessToken}`,
  });
}
