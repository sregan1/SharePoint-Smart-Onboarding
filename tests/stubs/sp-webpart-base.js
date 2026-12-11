// A stand-in for BaseClientSideWebPart that reproduces the hazard SPFx has: properties and
// context are not available until onInit has run, and reading them earlier throws.
class BaseClientSideWebPart {
  constructor() {
    this.__ready = false;
    this.__properties = {};
    this.__context = null;
    this.domElement = document.createElement('div');
  }
  get properties() {
    if (!this.__ready) throw new Error('properties read before onInit');
    return this.__properties;
  }
  get context() {
    if (!this.__ready) throw new Error('context read before onInit');
    return this.__context;
  }
  onInit() {
    this.__ready = true;
    return Promise.resolve();
  }
  // test hooks
  __setContext(ctx) { this.__context = ctx; }
  __setProperties(p) { this.__properties = p; }
}
module.exports = { BaseClientSideWebPart };
