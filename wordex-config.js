// Configuracao compartilhada do Wordex. Nao coloque a chave do Gemini aqui.
// Mantenha este arquivo junto de wordex.html e wordex.js.
const WORDEX_CONFIG = Object.freeze({
    serverUrl: 'http://127.0.0.1:8765',
    // Origens HTTP(S) autorizadas a usar a IA a partir de outro servidor (ex.: CRUDEX).
    allowedOrigins: [],
    // Credencial LOCAL do Wordex, nao e a chave do provedor de IA. Nao publique este arquivo.
    localAccessToken: '2270571f26a8d65f3721edb11ede562337acfc2075e90e41189b6fdfa7a0be3b'
});
if (typeof module !== 'undefined' && module.exports) module.exports = WORDEX_CONFIG;
