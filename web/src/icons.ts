// Clean inline Phosphor-inspired stroke icons (16x16 / 20x20, aria-hidden)
function svg(path: string, size = 16): string {
  return `<svg width="${size}" height="${size}" viewBox="0 0 256 256" fill="none" stroke="currentColor" stroke-width="18" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${path}</svg>`;
}

export const icons = {
  combine: svg(
    '<rect x="32" y="40" width="80" height="72" rx="8"/><rect x="144" y="40" width="80" height="72" rx="8"/><path d="M72 112v24a16 16 0 0 0 16 16h80a16 16 0 0 0 16-16v-24"/><path d="M128 152v64"/><path d="M100 192l28 24 28-24"/>',
    18,
  ),
  split: svg(
    '<circle cx="64" cy="76" r="24"/><circle cx="64" cy="180" r="24"/><path d="M84 92l128 96"/><path d="M84 164l128-96"/>',
    18,
  ),
  desktop: svg(
    '<rect x="28" y="40" width="200" height="136" rx="12"/><path d="M92 216h72"/><path d="M128 176v40"/>',
    18,
  ),
  plus: svg('<path d="M128 48v160M48 128h160"/>'),
  folder: svg(
    '<path d="M32 72a16 16 0 0 1 16-16h45l24 24h91a16 16 0 0 1 16 16v96a16 16 0 0 1-16 16H48a16 16 0 0 1-16-16V72z"/>',
  ),
  upload: svg(
    '<path d="M128 168V48"/><path d="M84 92l44-44 44 44"/><path d="M40 168v32a16 16 0 0 0 16 16h144a16 16 0 0 0 16-16v-32"/>',
    22,
  ),
  arrowUp: svg('<path d="M128 208V48"/><path d="M72 104l56-56 56 56"/>'),
  arrowDown: svg('<path d="M128 48v160"/><path d="M72 152l56 56 56-56"/>'),
  trash: svg(
    '<path d="M44 64h168"/><path d="M100 64V40h56v24"/><path d="M64 64l12 148a12 12 0 0 0 12 12h80a12 12 0 0 0 12-12l12-148"/>',
  ),
  close: svg('<path d="M64 64l128 128M192 64L64 192"/>'),
  play: svg('<polygon points="72 48 204 128 72 208 72 48" fill="currentColor" stroke="none"/>'),
  stop: svg('<rect x="64" y="64" width="128" height="128" rx="12" fill="currentColor" stroke="none"/>'),
  download: svg(
    '<path d="M128 40v124"/><path d="M84 120l44 44 44-44"/><path d="M40 176v24a16 16 0 0 0 16 16h144a16 16 0 0 0 16-16v-24"/>',
  ),
  archive: svg(
    '<rect x="32" y="48" width="192" height="40" rx="8"/><path d="M44 88v112a12 12 0 0 0 12 12h144a12 12 0 0 0 12-12V88"/><path d="M104 132h48"/>',
  ),
  shield: svg(
    '<path d="M128 32l84 32v56c0 56-36 92-84 108-48-16-84-52-84-108V64l84-32z"/><path d="M92 132l24 24 48-52"/>',
  ),
  warning: svg(
    '<path d="M128 36L28 208h200L128 36z"/><path d="M128 104v48"/><circle cx="128" cy="180" r="6" fill="currentColor" stroke="none"/>',
  ),
  check: svg('<path d="M48 136l52 52L208 76"/>'),
  clock: svg('<circle cx="128" cy="128" r="92"/><path d="M128 76v56l40 24"/>'),
  file: svg(
    '<path d="M56 36h96l48 48v136a12 12 0 0 1-12 12H56a12 12 0 0 1-12-12V48a12 12 0 0 1 12-12z"/><path d="M148 36v52h52"/>',
  ),
};
