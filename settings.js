// Publicación segura: no se expone el editor ni la API administrativa.
const path = require('path');
module.exports = {
    uiPort: Number(process.env.PORT || 10000),
    uiHost: '0.0.0.0',
    httpAdminRoot: false,
    httpNodeRoot: '/',
    flowFile: 'flows.json',
    functionExternalModules: false,
    functionGlobalContext: { moga08Excel: require('./moga08-excel') },
    credentialSecret: process.env.NODE_RED_CREDENTIAL_SECRET || 'moga08-publica-sin-credenciales',
    logging: { console: { level: 'info', metrics: false, audit: false } },
    editorTheme: { tours: false }
};
