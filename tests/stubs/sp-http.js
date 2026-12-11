// Minimal stand-in for @microsoft/sp-http so the service can run under plain Node.
class SPHttpClient {}
SPHttpClient.configurations = { v1: { flags: 'v1' } };
module.exports = { SPHttpClient, SPHttpClientResponse: class {} };
