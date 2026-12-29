/* global ORG_CONFIG */

function orgConfigValue(key) {
  if (typeof ORG_CONFIG === "undefined" || !ORG_CONFIG) {
    return undefined;
  }
  const value = ORG_CONFIG[key];
  if (typeof value !== "string" || !value.trim()) {
    return undefined;
  }
  return value.trim();
}

const APPLICATION_ID_PLACEHOLDER = "REPLACE_WITH_APPLICATION_ID";
const DEFAULT_APPLICATION_ID = orgConfigValue("applicationId") || APPLICATION_ID_PLACEHOLDER;
const DEFAULT_TENANT = orgConfigValue("tenant") || "organizations";
const DEFAULT_AUTHORITY_HOST = orgConfigValue("authorityHost") || "https://login.microsoftonline.com";
const DEFAULT_ACCOUNT_MODE = orgConfigValue("accountMode") || "work";
const DEFAULT_MEETING_MODE = orgConfigValue("meetingMode") || "direct";
const ORG_NAME = orgConfigValue("orgName") || "";
const ORG_OPTIONS_NOTICE = orgConfigValue("optionsNotice") || "";
const DEFAULT_SCOPES = [
  "OnlineMeetings.ReadWrite",
  "Calendars.ReadWrite",
  "offline_access",
  "openid",
  "profile"
];

function isPlaceholder(value) {
  if (!value) {
    return true;
  }
  return value === APPLICATION_ID_PLACEHOLDER;
}

function resolveDefaultApplicationId() {
  return DEFAULT_APPLICATION_ID;
}
