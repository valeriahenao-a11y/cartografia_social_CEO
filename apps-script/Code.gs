const DEFAULT_FOLDER_ID = '1C_XjG4Vpgwe6P6kdzL6fWEcLxvbP4mSp';

function doGet(e) {
  try {
    const fileName = String((e.parameter && e.parameter.name) || '').trim();
    const folderId = String((e.parameter && e.parameter.folderId) || DEFAULT_FOLDER_ID).trim();

    if (!fileName) {
      return jsonResponse({ error: 'Falta el nombre del archivo.' });
    }

    const folder = DriveApp.getFolderById(folderId);
    const candidates = [];

    const exactFiles = folder.getFilesByName(fileName);
    collectCandidates(exactFiles, candidates);

    for (const suffix of ['.xlsx', '.xls']) {
      const namedFiles = folder.getFilesByName(fileName + suffix);
      collectCandidates(namedFiles, candidates);
    }

    if (!candidates.length) {
      const normalizedTarget = normalizeFileName(fileName);
      const allFiles = folder.getFiles();
      while (allFiles.hasNext()) {
        const file = allFiles.next();
        if (normalizeFileName(file.getName()) === normalizedTarget) {
          candidates.push({ file: file });
        }
      }
    }

    if (!candidates.length) {
      return jsonResponse({ error: 'No se encontró el archivo "' + fileName + '" en la carpeta configurada.' });
    }

    candidates.sort((a, b) => b.file.getLastUpdated().getTime() - a.file.getLastUpdated().getTime());
    const file = candidates[0].file;
    let bytes;

    if (file.getMimeType() === MimeType.GOOGLE_SHEETS) {
      const exportUrl =
        'https://docs.google.com/spreadsheets/d/' + encodeURIComponent(file.getId()) +
        '/export?format=xlsx';
      const response = UrlFetchApp.fetch(exportUrl, {
        headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
        muteHttpExceptions: true
      });
      if (response.getResponseCode() !== 200) {
        throw new Error('No fue posible exportar la hoja actualizada.');
      }
      bytes = response.getContent();
    } else {
      bytes = file.getBlob().getBytes();
    }

    return jsonResponse({
      fileId: file.getId(),
      fileName: file.getName(),
      updatedAt: file.getLastUpdated().toISOString(),
      base64: Utilities.base64Encode(bytes)
    });
  } catch (error) {
    return jsonResponse({ error: String(error && error.message ? error.message : error) });
  }
}

function collectCandidates(iterator, candidates) {
  while (iterator.hasNext()) {
    candidates.push({ file: iterator.next() });
  }
}

function normalizeFileName(name) {
  return String(name || '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/\.(xlsx|xls)$/i, '')
    .replace(/[^a-z0-9]+/g, ' ')
    .trim()
    .toLowerCase();
}

function jsonResponse(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}
