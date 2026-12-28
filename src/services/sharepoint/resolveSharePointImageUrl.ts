import { SPHttpClient } from '@microsoft/sp-http';

interface ISharePointDriveItem {
  webUrl?: unknown;
}

const ACCEPT_HEADER: string = 'application/json;odata=nometadata';

function createShareId(shareUrl: string): string {
  const bytes: Uint8Array = new TextEncoder().encode(shareUrl);
  let binary: string = '';
  bytes.forEach((byte: number) => {
    binary += String.fromCharCode(byte);
  });
  return `u!${btoa(binary).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '')}`;
}

export async function resolveSharePointImageUrl(
  spHttpClient: SPHttpClient,
  imageUrl: string,
  baseUrl: string
): Promise<string> {
  const shareUrl: URL = new URL(imageUrl);
  const webUrl: URL = new URL(baseUrl);
  if (
    shareUrl.origin !== webUrl.origin ||
    !shareUrl.pathname.startsWith('/:i:/r/')
  ) {
    return imageUrl;
  }

  const shareId: string = createShareId(shareUrl.toString());
  const resolveUrl: string = `${shareUrl.origin}/_api/v2.0/shares/${shareId}/driveItem`;
  const response = await spHttpClient.get(
    resolveUrl,
    SPHttpClient.configurations.v1,
    { headers: { Accept: ACCEPT_HEADER } }
  );
  if (!response.ok) {
    throw new Error(
      `Could not resolve the SharePoint image link (${response.status} ${response.statusText}).`
    );
  }

  const driveItem: ISharePointDriveItem = await response.json() as ISharePointDriveItem;
  if (typeof driveItem.webUrl !== 'string' || !driveItem.webUrl.trim()) {
    throw new Error('The SharePoint image link did not resolve to a file URL.');
  }

  const fileUrl: URL = new URL(driveItem.webUrl);
  if (
    fileUrl.origin !== shareUrl.origin ||
    fileUrl.pathname.startsWith('/:i:/r/')
  ) {
    throw new Error('The SharePoint image link resolved to an unexpected URL.');
  }
  return fileUrl.toString();
}
