// =====================================================================
//  EXPORT DES DECKS TRM / PRM EN GOOGLE SLIDES
//  Le navigateur génère le .pptx (pptxgenjs) puis l'envoie par morceaux ;
//  le serveur l'écrit dans Drive via un upload « resumable » avec conversion
//  en Google Slides, directement dans le dossier du deck.
// =====================================================================

// Dossiers Drive cibles (ID = la fin de l'URL du dossier : drive.google.com/drive/folders/<ID>)
const DECK_FOLDERS = {
  trm: '1sEXd0DM0gKARXbL0jNQvlZFk_Mnkm_9p',   // 02 Communication > 023 Technical Review Meeting
  prm: '1rWeWd8UoO-7WljPo9r27ixPi2-_MPDMV'    // 02 Communication > 024 Project Review Meeting
};
const DECK_PPTX_MIME = 'application/vnd.openxmlformats-officedocument.presentationml.presentation';

// Nom libre dans le dossier : « NOM », sinon « NOM (2) », « NOM (3) »…
function deckFreeName_(folder, name) {
  let candidate = name, n = 1;
  while (folder.getFilesByName(candidate).hasNext()) candidate = name + ' (' + (++n) + ')';
  return candidate;
}

/**
 * Ouvre une session d'upload Drive (conversion en Google Slides).
 * @param {string} kind 'trm' | 'prm'
 * @param {string} name nom du fichier, sans extension
 * @param {number} totalBytes taille du .pptx en octets
 * @return {{session: string, name: string}}
 */
function deckUploadStart(kind, name, totalBytes) {
  const folderId = DECK_FOLDERS[kind];
  if (!folderId) throw new Error('Unknown deck type: ' + kind);
  let folder;
  try {
    folder = DriveApp.getFolderById(folderId);
  } catch (e) {
    throw new Error('Drive folder for the ' + kind.toUpperCase() + ' not found or not accessible (ID ' + folderId + '). Check DECK_FOLDERS in DeckExport.js.');
  }
  const finalName = deckFreeName_(folder, String(name || kind.toUpperCase()).trim());
  const res = UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=resumable&supportsAllDrives=true&fields=id,name,webViewLink', {
    method: 'post',
    contentType: 'application/json; charset=UTF-8',
    headers: {
      Authorization: 'Bearer ' + ScriptApp.getOAuthToken(),
      'X-Upload-Content-Type': DECK_PPTX_MIME,
      'X-Upload-Content-Length': String(totalBytes)
    },
    payload: JSON.stringify({ name: finalName, mimeType: 'application/vnd.google-apps.presentation', parents: [folderId] }),
    muteHttpExceptions: true
  });
  if (res.getResponseCode() !== 200) throw new Error('Drive refused the upload (' + res.getResponseCode() + '): ' + res.getContentText().slice(0, 300));
  const headers = res.getAllHeaders();
  const session = headers.Location || headers.location;
  if (!session) throw new Error('Drive did not return an upload session.');
  return { session: session, name: finalName };
}

/**
 * Envoie un morceau du .pptx (base64). Les morceaux doivent faire un multiple de 256 Ko, sauf le dernier.
 * @return {{done: boolean, id?: string, url?: string, name?: string}}
 */
function deckUploadChunk(session, b64, start, totalBytes) {
  const bytes = Utilities.base64Decode(b64);
  const end = start + bytes.length - 1;
  const res = UrlFetchApp.fetch(session, {
    method: 'put',
    contentType: DECK_PPTX_MIME,
    headers: { 'Content-Range': 'bytes ' + start + '-' + end + '/' + totalBytes },
    payload: bytes,
    muteHttpExceptions: true
  });
  const code = res.getResponseCode();
  if (code === 308) return { done: false };
  if (code === 200 || code === 201) {
    const f = JSON.parse(res.getContentText());
    return { done: true, id: f.id, name: f.name, url: f.webViewLink || ('https://docs.google.com/presentation/d/' + f.id + '/edit') };
  }
  throw new Error('Upload to Drive failed (' + code + '): ' + res.getContentText().slice(0, 300));
}
