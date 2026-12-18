import { describe, it, expect } from 'vitest';
import { buildResolveStrategies, encodeShareId, splitServerRelativePath } from '../src/lib/sharepointUrl';

// Example tenant only — the real folder link is never committed to the repository.
const SHARED_VIEW =
  'https://contoso-my.sharepoint.com/shared?listurl=https%3A%2F%2Fcontoso%2Dmy%2Esharepoint%2Ecom%2Fpersonal%2Fjane%5Fcontoso%5Fcom%2FDocuments&id=%2Fpersonal%2Fjane%5Fcontoso%5Fcom%2FDocuments%2FVYBE%202026&shareLink=1&ga=1';

describe('encodeShareId', () => {
  it('produces Graph u! base64url ids without padding', () => {
    const id = encodeShareId('https://onedrive.live.com/redir?resid=1231244193912!12&authKey=1201919!12921!1');
    expect(id).toBe('u!aHR0cHM6Ly9vbmVkcml2ZS5saXZlLmNvbS9yZWRpcj9yZXNpZD0xMjMxMjQ0MTkzOTEyITEyJmF1dGhLZXk9MTIwMTkxOSExMjkyMSEx');
  });
});

describe('splitServerRelativePath', () => {
  it('uses the list URL to find the library', () => {
    expect(splitServerRelativePath('/personal/jane_contoso_com/Documents/VYBE 2026/Day 1', '/personal/jane_contoso_com/Documents')).toEqual({
      sitePath: '/personal/jane_contoso_com', libraryName: 'Documents', folderPath: 'VYBE 2026/Day 1',
    });
  });
  it('falls back to /sites/<site>/<library>/ heuristics', () => {
    expect(splitServerRelativePath('/sites/Events/Shared%20Documents/VYBE%202026')).toEqual({
      sitePath: '/sites/Events', libraryName: 'Shared Documents', folderPath: 'VYBE 2026',
    });
  });
});

describe('buildResolveStrategies', () => {
  it('handles OneDrive "shared" view URLs (listurl + id)', () => {
    const s = buildResolveStrategies(SHARED_VIEW);
    expect(s[0]).toEqual({ kind: 'share', source: 'folder address', shareId: encodeShareId('https://contoso-my.sharepoint.com/personal/jane_contoso_com/Documents/VYBE%202026') });
    expect(s[1]).toEqual({ kind: 'sitePath', hostname: 'contoso-my.sharepoint.com', sitePath: '/personal/jane_contoso_com', libraryName: 'Documents', folderPath: 'VYBE 2026' });
    expect(s[2].kind).toBe('share');
  });
  it('uses sharing links directly', () => {
    const link = 'https://contoso-my.sharepoint.com/:f:/g/personal/jane_contoso_com/EAbCdEf?e=xyz';
    expect(buildResolveStrategies(link)).toEqual([{ kind: 'share', shareId: encodeShareId(link), source: 'sharing link' }]);
  });
  it('handles AllItems.aspx?id= views', () => {
    const s = buildResolveStrategies('https://contoso.sharepoint.com/sites/Events/Shared%20Documents/Forms/AllItems.aspx?id=%2Fsites%2FEvents%2FShared%20Documents%2FVYBE%202026');
    expect(s.find((x) => x.kind === 'sitePath')).toMatchObject({ sitePath: '/sites/Events', libraryName: 'Shared Documents', folderPath: 'VYBE 2026' });
  });
  it('rejects non-SharePoint URLs', () => {
    expect(() => buildResolveStrategies('https://example.com/folder')).toThrow(/SharePoint/);
    expect(() => buildResolveStrategies('not a url')).toThrow(/valid URL/);
  });
});
