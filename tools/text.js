import { createHash } from 'crypto';
import { google } from 'googleapis';
import { extractId } from '../google.js';

// Read and edit plain-text Drive files (.md, .txt, .json, ...) in place.
// `version` is the MD5 of the file's bytes, so it always describes exactly the
// content that was returned, and it changes only when the content does.

const MAX_BYTES = 5 * 1024 * 1024;
const FIELDS = 'id,name,mimeType,size,md5Checksum,webViewLink';

const md5 = (bytes) => createHash('md5').update(bytes).digest('hex');

function decodeText(bytes, name) {
  let text;
  try {
    // ignoreBOM keeps a leading BOM in the string, so it survives a round trip.
    text = new TextDecoder('utf-8', { fatal: true, ignoreBOM: true }).decode(bytes);
  } catch {
    throw new Error(`"${name}" is not UTF-8 text.`);
  }
  if (text.includes('\0')) throw new Error(`"${name}" looks like a binary file, not text.`);
  return text;
}

async function fetchText(drive, id) {
  const { data: meta } = await drive.files.get({ fileId: id, fields: FIELDS, supportsAllDrives: true });
  if (meta.mimeType.startsWith('application/vnd.google-apps.')) {
    throw new Error(`"${meta.name}" is a Google-native file (${meta.mimeType}), not a text file. Use the Docs or Sheets tools.`);
  }
  if (Number(meta.size) > MAX_BYTES) {
    throw new Error(`"${meta.name}" is ${meta.size} bytes; the limit is ${MAX_BYTES}.`);
  }
  const res = await drive.files.get(
    { fileId: id, alt: 'media', supportsAllDrives: true },
    { responseType: 'arraybuffer' }
  );
  const bytes = Buffer.from(res.data);
  return { meta, text: decodeText(bytes, meta.name), version: md5(bytes) };
}

export function applyEdits(text, edits) {
  edits.forEach(({ oldText, newText, replaceAll = false }, i) => {
    const label = `Edit ${i + 1}`;
    if (typeof oldText !== 'string' || !oldText) throw new Error(`${label}: oldText must be a non-empty string.`);
    if (typeof newText !== 'string') throw new Error(`${label}: newText must be a string.`);

    const first = text.indexOf(oldText);
    if (first === -1) throw new Error(`${label}: oldText was not found. Nothing was saved.`);
    if (!replaceAll && text.indexOf(oldText, first + 1) !== -1) {
      throw new Error(`${label}: oldText appears more than once. Include more surrounding text, or set replaceAll. Nothing was saved.`);
    }
    // split/join and slice, not String.replace, so "$&" in newText stays literal.
    text = replaceAll
      ? text.split(oldText).join(newText)
      : text.slice(0, first) + newText + text.slice(first + oldText.length);
  });
  return text;
}

export async function readTextFile(auth, { fileId }) {
  const drive = google.drive({ version: 'v3', auth });
  const { meta, text, version } = await fetchText(drive, extractId(fileId));
  return `${meta.name}\n  ID: ${meta.id}\n  Type: ${meta.mimeType}\n  Version: ${version}\n  URL: ${meta.webViewLink}\n--- content ---\n${text}`;
}

export async function updateTextFile(auth, { fileId, version, edits, content }) {
  if (!version) throw new Error('version is required. Get it from read_text_file.');
  const hasEdits = Array.isArray(edits) && edits.length > 0;
  const hasContent = typeof content === 'string';
  if (hasEdits === hasContent) throw new Error('Provide either edits or content, not both.');

  const drive = google.drive({ version: 'v3', auth });
  const id = extractId(fileId);
  const current = await fetchText(drive, id);
  if (current.version !== version) {
    throw new Error(`"${current.meta.name}" has changed since it was read (now ${current.version}). Read it again and redo the edit. Nothing was saved.`);
  }

  const updated = hasEdits ? applyEdits(current.text, edits) : content;
  if (!updated) throw new Error('Refusing to save an empty file. Use trash_file to remove it.');
  if (updated === current.text) return `No change: "${current.meta.name}" already has this content.\n  Version: ${version}`;

  const bytes = Buffer.from(updated, 'utf-8');
  if (bytes.length > MAX_BYTES) throw new Error(`The new content is ${bytes.length} bytes; the limit is ${MAX_BYTES}.`);

  const { data: saved } = await drive.files.update({
    fileId: id,
    media: { mimeType: current.meta.mimeType, body: updated },
    fields: FIELDS,
    supportsAllDrives: true,
  });
  const newVersion = md5(bytes);
  if (saved.md5Checksum && saved.md5Checksum !== newVersion) {
    throw new Error(`"${saved.name}" was saved, but Drive reports different content than was sent. Read it again before editing further.`);
  }
  return `Updated "${saved.name}" (${bytes.length} bytes)\n  ID: ${saved.id}\n  Version: ${newVersion}\n  URL: ${saved.webViewLink}`;
}

// ── Tool definitions ──────────────────────────────────────────────────────────

export const TOOLS = [
  {
    name: 'read_text_file',
    fn: readTextFile,
    description: 'Read a plain-text Drive file (.md, .txt, .json, .csv, ...) exactly as stored. Returns its content after the "--- content ---" line, and a version to pass to update_text_file. Not for Google Docs or Sheets.',
    inputSchema: {
      type: 'object',
      properties: { fileId: { type: 'string', description: 'File ID or URL' } },
      required: ['fileId'],
    },
  },
  {
    name: 'update_text_file',
    fn: updateTextFile,
    description: 'Edit a plain-text Drive file (.md, .txt, .json, .csv, ...) in place, keeping the same file ID and link. Call read_text_file first and pass its version; the update is refused if the file changed since. Prefer edits (exact find-and-replace, applied in order, all or nothing) over content (replaces the whole file).',
    inputSchema: {
      type: 'object',
      properties: {
        fileId: { type: 'string', description: 'File ID or URL' },
        version: { type: 'string', description: 'Version returned by read_text_file or by the last update_text_file' },
        edits: {
          type: 'array',
          description: 'Exact replacements, applied in order',
          items: {
            type: 'object',
            properties: {
              oldText: { type: 'string', description: 'Exact text to find; must appear once unless replaceAll is true' },
              newText: { type: 'string', description: 'Replacement text; empty string deletes oldText' },
              replaceAll: { type: 'boolean', description: 'Replace every occurrence (default false)' },
            },
            required: ['oldText', 'newText'],
          },
        },
        content: { type: 'string', description: 'Full new content (alternative to edits)' },
      },
      required: ['fileId', 'version'],
    },
  },
];
