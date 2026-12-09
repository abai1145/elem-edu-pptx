/**
 * Thin forwarding shim -> Single Source of Truth: `../skills/elem-edu-pptx/scripts/vault_helper.js`
 * Preserves 100% backward compatibility for `02_engine_and_tools/vault_helper.js` callers without code duplication.
 */
"use strict";
const path = require("path");
module.exports = require(path.join(__dirname, "..", "skills", "elem-edu-pptx", "scripts", "vault_helper.js"));
