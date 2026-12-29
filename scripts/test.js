const fs = require("fs");
const path = require("path");
const vm = require("vm");
const assert = require("assert");
const os = require("os");

function loadGlobals(...files) {
  const context = vm.createContext({ console, URL });
  for (const file of files) {
    const code = fs.readFileSync(file, "utf8");
    vm.runInContext(code, context, { filename: file });
  }
  return context;
}

const root = path.resolve(__dirname, "..");
const orgConfigPath = path.join(root, "shared", "org-config.js");
const constantsPath = path.join(root, "shared", "constants.js");
const validationPath = path.join(root, "shared", "validation.js");
const optionsPath = path.join(root, "options", "options.js");

const ctx = loadGlobals(orgConfigPath, constantsPath, validationPath);
const get = expression => vm.runInContext(expression, ctx);

assert.strictEqual(get("ORG_CONFIG"), null);
assert.strictEqual(get("DEFAULT_APPLICATION_ID"), "REPLACE_WITH_APPLICATION_ID");
assert.strictEqual(get("DEFAULT_TENANT"), "organizations");
assert.strictEqual(get("DEFAULT_MEETING_MODE"), "direct");
assert.strictEqual(get("ORG_NAME"), "");
assert.strictEqual(get("isPlaceholder")("REPLACE_WITH_APPLICATION_ID"), true);
assert.strictEqual(get("isPlaceholder")("not-a-placeholder"), false);

const okAuthority = get("normalizeAuthorityHost")("https://login.microsoftonline.com");
assert.strictEqual(okAuthority.ok, true);
assert.strictEqual(okAuthority.normalized, "https://login.microsoftonline.com");

const badAuthority = get("normalizeAuthorityHost")("http://login.microsoftonline.com");
assert.strictEqual(badAuthority.ok, false);

const pathAuthority = get("normalizeAuthorityHost")("https://login.microsoftonline.com/tenant");
assert.strictEqual(pathAuthority.ok, false);

const okTenantGuid = get("normalizeTenant")("9188040d-6c67-4c5b-b112-36a304b66dad");
assert.strictEqual(okTenantGuid.ok, true);

const okTenantDomain = get("normalizeTenant")("example.onmicrosoft.com");
assert.strictEqual(okTenantDomain.ok, true);

const okTenantSpecial = get("normalizeTenant")("organizations");
assert.strictEqual(okTenantSpecial.ok, true);

const okTenantAlias = get("normalizeTenant")("consumer");
assert.strictEqual(okTenantAlias.ok, true);
assert.strictEqual(okTenantAlias.normalized, "consumers");

const badTenant = get("normalizeTenant")("not a tenant");
assert.strictEqual(badTenant.ok, false);

const validation = get("validateSettings")({
  authorityHost: "https://login.microsoftonline.com",
  tenant: "organizations"
});
assert.strictEqual(validation.ok, true);

const warningSuppressed = get("validateSettings")({
  authorityHost: "https://login.contoso.example",
  tenant: "organizations",
  allowCustomAuthorityHost: true
});
assert.strictEqual(warningSuppressed.ok, true);
assert.strictEqual(warningSuppressed.warnings.length, 0);

console.log("All tests passed.");

const optionsSource = fs.readFileSync(optionsPath, "utf8");
assert.ok(
  /browser\.storage\.local\.get\(\{[^}]*tenant:\s*DEFAULT_TENANT[^}]*\}\)/s.test(optionsSource),
  "options.js should load tenant default before validating test connection"
);

console.log("UI defaults test passed.");

// --- Org config build ---------------------------------------------------

const buildLib = require("./build.js");

function loadWithOrgConfig(config) {
  const context = vm.createContext({ console, URL });
  vm.runInContext(buildLib.renderOrgConfigJs(config), context);
  vm.runInContext(fs.readFileSync(constantsPath, "utf8"), context);
  return expression => vm.runInContext(expression, context);
}

const templateRaw = JSON.parse(fs.readFileSync(path.join(root, "org-config.template.json"), "utf8"));
for (const key of [...buildLib.RUNTIME_KEYS, ...buildLib.BUILD_KEYS]) {
  assert.ok(templateRaw[key], `org-config.template.json needs an example value for "${key}"`);
  assert.ok(templateRaw[`_${key}`], `org-config.template.json needs an explanation "_${key}"`);
}

const exampleConfig = buildLib.readConfigFile(path.join(root, "org-config.template.json"));
const orgGet = loadWithOrgConfig(exampleConfig);
assert.strictEqual(orgGet("DEFAULT_APPLICATION_ID"), exampleConfig.applicationId);
assert.strictEqual(orgGet("DEFAULT_TENANT"), exampleConfig.tenant);
assert.strictEqual(orgGet("DEFAULT_MEETING_MODE"), "calendar");
assert.strictEqual(orgGet("ORG_NAME"), "Contoso");
assert.strictEqual(orgGet("isPlaceholder")(orgGet("DEFAULT_APPLICATION_ID")), false);
assert.strictEqual(orgGet("typeof ORG_CONFIG.addonId"), "undefined", "build-only keys must not reach runtime");

const baseManifest = JSON.parse(fs.readFileSync(path.join(root, "manifest.json"), "utf8"));
const patched = buildLib.patchManifest(baseManifest, exampleConfig);
assert.strictEqual(patched.browser_specific_settings.gecko.id, exampleConfig.addonId);
assert.strictEqual(patched.name, exampleConfig.name);
assert.strictEqual(patched.version, `${baseManifest.version}.1`);
assert.strictEqual(patched.browser_specific_settings.gecko.update_url, exampleConfig.updateUrl);
assert.ok(baseManifest.browser_specific_settings.gecko.update_url.startsWith("https://github.com/"), "generic build updates from GitHub releases");
assert.strictEqual(buildLib.resolveVersionSuffix(["--version-suffix", "57"]), "57");
assert.throws(() => buildLib.resolveVersionSuffix(["--version-suffix", "x"]));
assert.strictEqual(buildLib.resolveUpdateUrl(["--update-url", "https://pages.example/p/s3cr3t/updates.json"]), "https://pages.example/p/s3cr3t/updates.json");
assert.throws(() => buildLib.resolveUpdateUrl(["--update-url", "http://pages.example/updates.json"]));
const urlOut = fs.mkdtempSync(path.join(os.tmpdir(), "tb-teams-build-"));
try {
  const urlBuild = buildLib.build({ outDir: urlOut, updateUrl: "https://pages.example/p/s3cr3t/updates.json" });
  assert.strictEqual(urlBuild.manifest.browser_specific_settings.gecko.update_url, "https://pages.example/p/s3cr3t/updates.json", "--update-url overrides the manifest");
} finally {
  fs.rmSync(urlOut, { recursive: true, force: true });
}
assert.strictEqual(buildLib.validateConfig({ updateUrl: "http://insecure.example/updates.json" }).errors.length, 1);
assert.strictEqual(baseManifest.browser_specific_settings.gecko.id, "tb-teams-integration@pressler.pro", "source manifest must stay generic");
assert.ok(baseManifest.background.scripts.indexOf("shared/org-config.js") < baseManifest.background.scripts.indexOf("shared/constants.js"));

const invalid = buildLib.validateConfig({
  applicationId: "nope",
  tenant: "not a tenant",
  meetingMode: "zoom",
  colour: "blue",
  _comment: "ignored"
});
assert.strictEqual(invalid.errors.length, 4);
assert.strictEqual(buildLib.validateConfig({ tenant: "organisation" }).config.tenant, "organizations");

assert.strictEqual(buildLib.resolveConfigPath(["--no-config"], { TB_TEAMS_CONFIG: "x.json" }), null);
assert.strictEqual(buildLib.resolveConfigPath(["--config", "a.json"], {}), path.resolve("a.json"));
assert.strictEqual(buildLib.resolveConfigPath([], { TB_TEAMS_CONFIG: "b.json" }), path.resolve("b.json"));

const tmpOut = fs.mkdtempSync(path.join(os.tmpdir(), "tb-teams-build-"));
try {
  const result = buildLib.build({ configPath: path.join(root, "org-config.template.json"), outDir: tmpOut, versionSuffix: "57" });
  assert.strictEqual(result.manifest.version, `${baseManifest.version}.57`, "--version-suffix overrides the config");
  const updates = JSON.parse(fs.readFileSync(result.updatesPath, "utf8"));
  const entry = updates.addons[exampleConfig.addonId].updates[0];
  assert.strictEqual(entry.version, `${baseManifest.version}.57`);
  assert.strictEqual(entry.update_link, "https://intranet.contoso.example/thunderbird/tb-teams/tb-teams-integration-contoso.xpi");
  const xpiHash = require("crypto").createHash("sha256").update(fs.readFileSync(result.xpiPath)).digest("hex");
  assert.strictEqual(entry.update_hash, `sha256:${xpiHash}`);
  assert.ok(fs.existsSync(result.xpiPath));
  assert.strictEqual(path.basename(result.xpiPath), "tb-teams-integration-contoso.xpi");
  const staged = fs.readFileSync(path.join(result.stageDir, "shared", "org-config.js"), "utf8");
  assert.ok(staged.includes(exampleConfig.applicationId));
  assert.strictEqual(fs.readFileSync(orgConfigPath, "utf8").includes("const ORG_CONFIG = null;"), true, "source org-config.js must stay untouched");
} finally {
  fs.rmSync(tmpOut, { recursive: true, force: true });
}

console.log("Org config build test passed.");

// node scripts/test.js --config <file>: validate a real org config and check its values reach runtime.
const configArg = process.argv.indexOf("--config");
if (configArg !== -1) {
  const configFile = path.resolve(process.argv[configArg + 1] || "");
  const realConfig = buildLib.readConfigFile(configFile);
  const realGet = loadWithOrgConfig(realConfig);
  for (const [key, constant] of [
    ["applicationId", "DEFAULT_APPLICATION_ID"],
    ["tenant", "DEFAULT_TENANT"],
    ["meetingMode", "DEFAULT_MEETING_MODE"],
    ["accountMode", "DEFAULT_ACCOUNT_MODE"]
  ]) {
    if (realConfig[key]) {
      assert.strictEqual(realGet(constant), realConfig[key], `${key} should become ${constant}`);
    }
  }
  console.log(`Org config ${path.relative(root, configFile)} is valid.`);
}
