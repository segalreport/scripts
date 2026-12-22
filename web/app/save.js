// Saving a generated file. On the real site this is an ordinary browser
// download. Inside a claude.ai preview, page-started downloads are blocked,
// so it goes through the preview's downloads capability instead.

let previewDownloads; // undefined = not checked yet, null = not available

async function previewSaver() {
  if (previewDownloads !== undefined) return previewDownloads;
  previewDownloads = null;
  if (window.claude?.use) {
    try {
      previewDownloads = await window.claude.use("downloads");
    } catch {
      previewDownloads = null;
    }
  }
  return previewDownloads;
}

export function inPreview() {
  return !!window.claude?.use;
}

export async function saveBlob(blob, filename) {
  const preview = await previewSaver();
  if (preview) {
    await preview.save({ filename, data: blob });
    return;
  }
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  document.body.append(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 120000);
}
