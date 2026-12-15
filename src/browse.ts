export function initialMode(params: URLSearchParams) {
  const mode = params.get('mode');
  const readOnly = mode === 'readonly' || ['1', 'true'].includes(params.get('readonly') ?? '');
  return { readOnly, browseMode: readOnly || mode === 'browse' || mode === 'view' };
}

export function allowsEditing(hasEditor: boolean, browsing: boolean, loading: boolean, presenting: boolean) {
  return hasEditor && !browsing && !loading && !presenting;
}
