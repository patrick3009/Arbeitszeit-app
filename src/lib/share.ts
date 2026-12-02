const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

/** Teilt die Datei über das Teilen-Menü des Handys, sonst normaler Download. */
export async function shareOrDownload(data: ArrayBuffer | Blob, fileName: string, mime = XLSX_MIME): Promise<'shared' | 'downloaded' | 'cancelled'> {
  const blob = data instanceof Blob ? data : new Blob([data], { type: mime });
  const file = new File([blob], fileName, { type: mime });
  if (navigator.canShare?.({ files: [file] })) {
    try {
      // Nur die Datei teilen: ein zusätzlicher Titel wird auf dem iPhone sonst als eigenes Textdokument mitgeschickt.
      await navigator.share({ files: [file] });
      return 'shared';
    } catch (e) {
      if ((e as Error).name === 'AbortError') return 'cancelled';
    }
  }
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 10_000);
  return 'downloaded';
}
