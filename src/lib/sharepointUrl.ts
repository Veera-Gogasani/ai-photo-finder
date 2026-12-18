/**
 * Turns the many kinds of SharePoint / OneDrive folder links people copy from the browser
 * into strategies Microsoft Graph can resolve.
 *
 * Supported inputs
 *  - Sharing links:           https://tenant-my.sharepoint.com/:f:/g/personal/user/EAbc...
 *  - "Shared" / list views:   https://host/shared?listurl=<library>&id=<server-relative folder>
 *                             https://host/.../Forms/AllItems.aspx?id=<server-relative folder>
 *                             https://host/.../onedrive.aspx?id=<server-relative folder>
 *  - Direct folder URLs:      https://host/personal/user/Documents/Folder/Sub
 *                             https://host/sites/Site/Shared%20Documents/Folder
 */

export type ResolveStrategy =
  | { kind: 'share'; shareId: string; source: string }
  | { kind: 'sitePath'; hostname: string; sitePath: string; libraryName: string; folderPath: string };

/** Graph "shares" id: "u!" + unpadded base64url of the absolute URL. */
export function encodeShareId(url: string): string {
  const bytes = new TextEncoder().encode(url);
  let bin = '';
  bytes.forEach((b) => (bin += String.fromCharCode(b)));
  const b64 = btoa(bin).replace(/=+$/, '').replace(/\//g, '_').replace(/\+/g, '-');
  return 'u!' + b64;
}

function trimSlashes(s: string): string {
  return s.replace(/^\/+|\/+$/g, '');
}

/**
 * Splits a server-relative path such as "/personal/jane_contoso_com/Documents/VYBE 2026/Day 1"
 * into site path, library name and folder path inside the library.
 */
export function splitServerRelativePath(
  serverRelative: string,
  libraryServerRelative?: string,
): { sitePath: string; libraryName: string; folderPath: string } | null {
  const path = '/' + trimSlashes(decodeURIComponent(serverRelative));
  if (libraryServerRelative) {
    const lib = '/' + trimSlashes(decodeURIComponent(libraryServerRelative));
    if (path === lib || path.startsWith(lib + '/')) {
      const segs = lib.split('/').filter(Boolean);
      const libraryName = segs.pop() ?? '';
      return {
        sitePath: '/' + segs.join('/'),
        libraryName,
        folderPath: trimSlashes(path.slice(lib.length)),
      };
    }
  }
  // Heuristic: /personal/<user>/<lib>/... or /sites|teams/<site>/<lib>/...
  const segs = path.split('/').filter(Boolean);
  if (segs.length >= 3 && ['personal', 'sites', 'teams'].includes(segs[0].toLowerCase())) {
    return {
      sitePath: '/' + segs.slice(0, 2).join('/'),
      libraryName: segs[2],
      folderPath: segs.slice(3).join('/'),
    };
  }
  return null;
}

function isSharingLink(u: URL): boolean {
  // e.g. /:f:/g/personal/..., /:f:/s/Site/..., /:i:/r/...
  return /^\/:[a-z]:\//i.test(u.pathname);
}

/** Returns resolution strategies in the order they should be tried. */
export function buildResolveStrategies(raw: string): ResolveStrategy[] {
  const input = raw.trim();
  let u: URL;
  try {
    u = new URL(input);
  } catch {
    throw new Error('The configured SharePoint folder link is not a valid URL.');
  }
  if (!/\.sharepoint\.(com|us|de|cn)$/i.test(u.hostname) && !/sharepoint/i.test(u.hostname)) {
    throw new Error('The configured folder link is not a SharePoint or OneDrive for Business URL.');
  }

  const strategies: ResolveStrategy[] = [];
  const hostname = u.hostname;

  if (isSharingLink(u)) {
    strategies.push({ kind: 'share', shareId: encodeShareId(input), source: 'sharing link' });
    return strategies;
  }

  const id = u.searchParams.get('id');
  const listUrl = u.searchParams.get('listurl');
  let split: ReturnType<typeof splitServerRelativePath> = null;
  let serverRelative: string | null = null;

  if (id) {
    serverRelative = id;
    let libRel: string | undefined;
    if (listUrl) {
      try {
        libRel = new URL(listUrl).pathname;
      } catch {
        libRel = listUrl;
      }
    }
    split = splitServerRelativePath(id, libRel);
  } else {
    serverRelative = u.pathname;
    split = splitServerRelativePath(u.pathname);
  }

  if (serverRelative) {
    const abs = `https://${hostname}/${trimSlashes(decodeURIComponent(serverRelative))
      .split('/')
      .map(encodeURIComponent)
      .join('/')}`;
    strategies.push({ kind: 'share', shareId: encodeShareId(abs), source: 'folder address' });
  }
  if (split) {
    strategies.push({ kind: 'sitePath', hostname, ...split });
  }
  // Last resort: the pasted URL itself.
  strategies.push({ kind: 'share', shareId: encodeShareId(input), source: 'original link' });
  return strategies;
}
