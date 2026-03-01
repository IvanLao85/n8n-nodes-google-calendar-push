const { src, dest } = require('gulp');

/**
 * Copia tutti i file SVG (e PNG se presenti) dalle cartelle sorgente
 * alla cartella dist/, mantenendo la struttura delle sottocartelle.
 * Richiesto da n8n per mostrare le icone dei nodi.
 */
function buildIcons() {
  return src(
    ['nodes/**/*.svg', 'nodes/**/*.png', 'credentials/**/*.svg'],
    { base: '.' }
  ).pipe(dest('dist'));
}

exports['build:icons'] = buildIcons;
