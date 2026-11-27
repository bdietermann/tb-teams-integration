/* global ChromeUtils, Components */

const { ExtensionCommon } = ChromeUtils.importESModule(
  "resource://gre/modules/ExtensionCommon.sys.mjs"
);

let Services = null;
try {
  ({ Services } = ChromeUtils.importESModule("resource://gre/modules/Services.sys.mjs"));
} catch (err) {
  try {
    ({ Services } = ChromeUtils.importESModule("resource:///modules/Services.sys.mjs"));
  } catch (err2) {
    Services = globalThis.Services || null;
  }
}

// dialogId -> { win, getDoc, isTab, disabled }. A target is either an event
// dialog window or an event tab (its iframe) in the main window.
const dialogTargets = new Map();
let nextDialogId = 1;
let eventFire = null;
let windowListenerRegistered = false;
let teamsIconUrl = null;
let windowListener = null;
let debugEnabled = false;
const OBSERVER_TIMEOUT_MS = 10000;
const BUTTON_ID = "tb-teams-create-button";
const TAB_TOOLBAR_ID = "event-tab-toolbar";
const TAB_MONITOR_NAME = "tbTeamsIntegration";

function log(message) {
  if (!debugEnabled) {
    return;
  }
  const text = `[tb-teams] ${message}`;
  try {
    Services?.console?.logStringMessage(text);
  } catch (err) {
    // Ignore logging errors.
  }
  try {
    console.log(text);
  } catch (err) {
    // Ignore console errors.
  }
}

function isEventDialog(win) {
  try {
    const doc = win?.document;
    if (!doc) {
      return false;
    }
    const windowType = doc.documentElement?.getAttribute("windowtype");
    if (windowType === "Calendar:EventDialog") {
      return true;
    }
    const href = doc.location?.href || "";
    return href.includes("calendar-event-dialog.xhtml");
  } catch (err) {
    return false;
  }
}

function isMainWindow(win) {
  try {
    return win?.document?.documentElement?.getAttribute("windowtype") === "mail:3pane";
  } catch (err) {
    return false;
  }
}

function describeWindow(win) {
  try {
    const doc = win?.document;
    const windowType = doc?.documentElement?.getAttribute("windowtype") || "unknown";
    const href = doc?.location?.href || "unknown";
    return `windowtype=${windowType} href=${href}`;
  } catch (err) {
    return "windowtype=unknown href=unknown";
  }
}

function getDialogDoc(win) {
  const doc = win.document;
  const iframe = doc.getElementById("calendar-item-panel-iframe");
  if (iframe?.contentDocument) {
    return iframe.contentDocument;
  }
  return doc;
}

function findToolbar(doc) {
  if (!doc) {
    return null;
  }
  return (
    doc.getElementById("event-toolbar") ||
    doc.getElementById("event-toolbarbutton-bar") ||
    doc.querySelector("toolbar#event-toolbar, toolbar#event-toolbarbutton-bar")
  );
}

function readDateTime(picker) {
  if (!picker) {
    return null;
  }

  if (picker.dateValue) {
    if (picker.dateValue instanceof Date) {
      return picker.dateValue;
    }
    if (picker.dateValue.jsDate instanceof Date) {
      return picker.dateValue.jsDate;
    }
    if (typeof picker.dateValue.toISOString === "function") {
      const iso = picker.dateValue.toISOString();
      const parsed = new Date(iso);
      if (!Number.isNaN(parsed.getTime())) {
        return parsed;
      }
    }
  }

  const raw = picker.value || picker.getAttribute("value") || "";
  if (!raw) {
    return null;
  }
  const parsed = new Date(raw);
  if (Number.isNaN(parsed.getTime())) {
    return null;
  }
  return parsed;
}

function formatDateTimeWithOffset(date) {
  const pad2 = value => String(value).padStart(2, "0");
  const year = date.getFullYear();
  const month = pad2(date.getMonth() + 1);
  const day = pad2(date.getDate());
  const hours = pad2(date.getHours());
  const minutes = pad2(date.getMinutes());
  const seconds = pad2(date.getSeconds());
  const offsetMinutes = date.getTimezoneOffset();
  const offsetTotal = Math.abs(offsetMinutes);
  const offsetHours = pad2(Math.floor(offsetTotal / 60));
  const offsetMins = pad2(offsetTotal % 60);
  const sign = offsetMinutes <= 0 ? "+" : "-";
  return `${year}-${month}-${day}T${hours}:${minutes}:${seconds}${sign}${offsetHours}:${offsetMins}`;
}

function normalizeAllDayTimes(start, end) {
  if (!start) {
    return { start, end };
  }
  const normalizedStart = new Date(start);
  normalizedStart.setHours(0, 0, 0, 0);
  let normalizedEnd = end ? new Date(end) : null;
  if (normalizedEnd) {
    normalizedEnd.setHours(0, 0, 0, 0);
  } else {
    normalizedEnd = new Date(normalizedStart);
    normalizedEnd.setDate(normalizedEnd.getDate() + 1);
  }
  if (normalizedEnd <= normalizedStart) {
    normalizedEnd = new Date(normalizedStart);
    normalizedEnd.setDate(normalizedEnd.getDate() + 1);
  }
  return { start: normalizedStart, end: normalizedEnd };
}

function buildPayload(doc) {
  const title = doc.getElementById("item-title")?.value || "";
  const location = doc.getElementById("item-location")?.value || "";
  const allDay = !!doc.getElementById("event-all-day")?.checked;
  const startPicker = doc.getElementById("event-starttime");
  const endPicker = doc.getElementById("event-endtime");
  let start = readDateTime(startPicker);
  let end = readDateTime(endPicker);
  if (allDay) {
    const normalized = normalizeAllDayTimes(start, end);
    start = normalized.start;
    end = normalized.end;
  }

  let descriptionText = "";
  const editor = doc.getElementById("item-description");
  if (editor?.contentDocument?.body) {
    descriptionText = editor.contentDocument.body.textContent || "";
  }

  return {
    title,
    location,
    isAllDay: allDay,
    startDateTime: start ? formatDateTimeWithOffset(start) : "",
    endDateTime: end ? formatDateTimeWithOffset(end) : "",
    descriptionText
  };
}

// `owner` (dialog window or tab iframe) carries the id, so repeated calls
// return the same target.
function registerTarget(owner, target) {
  if (!owner.__teamsDialogId) {
    owner.__teamsDialogId = nextDialogId++;
    dialogTargets.set(owner.__teamsDialogId, { disabled: false, ...target });
  }
  return owner.__teamsDialogId;
}

function ensureDialogId(win) {
  return registerTarget(win, { win, getDoc: () => getDialogDoc(win), isTab: false });
}

function ensureTabTargetId(win, iframe) {
  return registerTarget(iframe, { win, getDoc: () => iframe.contentDocument, isTab: true });
}

function fireButtonClick(dialogId) {
  if (!eventFire) {
    return;
  }
  const doc = dialogTargets.get(dialogId)?.getDoc();
  if (!doc) {
    log(`No document for dialogId=${dialogId}.`);
    return;
  }
  eventFire.async({ dialogId, ...buildPayload(doc) });
}

function ensureButton(toolbar, onCommand) {
  const doc = toolbar.ownerDocument;
  let button = doc.getElementById(BUTTON_ID);
  if (!button) {
    const buttonFactory = doc.createXULElement ? doc.createXULElement.bind(doc) : doc.createElement.bind(doc);
    button = buttonFactory("toolbarbutton");
    button.setAttribute("id", BUTTON_ID);
    // event-only: Thunderbird hides these buttons when editing tasks.
    button.setAttribute("class", "toolbarbutton-1 event-only");
    button.setAttribute("label", "Teams meeting");
    button.setAttribute("tooltiptext", "Create Teams meeting");
    if (teamsIconUrl) {
      button.setAttribute("image", teamsIconUrl);
    }
    button.addEventListener("command", onCommand);
    toolbar.appendChild(button);
    log("Teams button inserted.");
  }
  return button;
}

function setButtonDisabled(button, disabled) {
  if (disabled) {
    button.setAttribute("disabled", "true");
  } else {
    button.removeAttribute("disabled");
  }
}

function createTeamsButtonInDoc(doc, win, dialogId) {
  const toolbar = findToolbar(doc);
  if (!toolbar) {
    log("Toolbar not found in document.");
    return false;
  }
  const button = ensureButton(toolbar, () => fireButtonClick(dialogId));
  setButtonDisabled(button, dialogTargets.get(dialogId)?.disabled);
  return true;
}

// --- Event tabs (calendar.item.editInTab) -------------------------------
// The main window has a single event toolbar (#event-tab-toolbar) that
// Thunderbird moves into whichever event/task tab is active, so the button is
// injected once per main window and acts on the currently selected tab.

function getCurrentEventTab(win) {
  const tab = win.document.getElementById("tabmail")?.currentTabInfo;
  return tab?.mode?.type === "calendarEvent" && tab.iframe ? tab : null;
}

function syncTabButtonState(win) {
  const button = win.document.getElementById(BUTTON_ID);
  if (!button) {
    return;
  }
  // The toolbar is shared with task tabs, where the event-only CSS doesn't
  // apply, so hide the button explicitly unless an event tab is active.
  const eventTab = getCurrentEventTab(win);
  button.hidden = !eventTab;
  const dialogId = eventTab?.iframe.__teamsDialogId;
  setButtonDisabled(button, !!(dialogId && dialogTargets.get(dialogId)?.disabled));
}

function injectTabButton(win) {
  const toolbar = win.document.getElementById(TAB_TOOLBAR_ID);
  if (!toolbar) {
    log("Event tab toolbar not found in main window.");
    return;
  }
  ensureButton(toolbar, () => {
    const tab = getCurrentEventTab(win);
    if (!tab) {
      log("Teams button clicked, but the current tab is not an event tab.");
      return;
    }
    fireButtonClick(ensureTabTargetId(win, tab.iframe));
  });
  syncTabButtonState(win);
}

function attachToMainWindow(win) {
  if (win.__teamsTabMonitor) {
    return;
  }
  injectTabButton(win);
  const tabmail = win.document.getElementById("tabmail");
  if (!tabmail?.registerTabMonitor) {
    log("tabmail not available; event tab integration limited.");
    return;
  }
  const monitor = {
    monitorName: TAB_MONITOR_NAME,
    onTabTitleChanged() {},
    onTabOpened() {},
    onTabPersist() {
      return null;
    },
    onTabRestored() {},
    onTabSwitched(tab) {
      const type = tab?.mode?.type;
      if (type === "calendarEvent" || type === "calendarTask") {
        injectTabButton(win);
      }
    },
    onTabClosing(tab) {
      const dialogId = tab?.iframe?.__teamsDialogId;
      if (dialogId) {
        dialogTargets.delete(dialogId);
      }
    }
  };
  tabmail.registerTabMonitor(monitor);
  win.__teamsTabMonitor = monitor;
  log("Main window attached for event tabs.");
}

function detachFromWindow(win) {
  try {
    clearObserver(win);
    if (win.__teamsTabMonitor) {
      win.document.getElementById("tabmail")?.unregisterTabMonitor(win.__teamsTabMonitor);
      delete win.__teamsTabMonitor;
    }
    for (const doc of new Set([win.document, getDialogDoc(win)])) {
      doc?.getElementById(BUTTON_ID)?.remove();
    }
    delete win.__teamsDialogId;
  } catch (err) {
    log(`Detaching from window failed: ${err}`);
  }
}

function updateButtonState(dialogId, disabled) {
  const target = dialogTargets.get(dialogId);
  if (!target) {
    return;
  }
  target.disabled = Boolean(disabled);
  if (target.isTab) {
    syncTabButtonState(target.win);
  } else {
    createTeamsButton(target.win);
  }
}

function clearObserver(win) {
  if (win?.__teamsObserver) {
    win.__teamsObserver.disconnect();
    win.__teamsObserver = null;
  }
  if (win?.__teamsObserverTimer) {
    win.clearTimeout(win.__teamsObserverTimer);
    win.__teamsObserverTimer = null;
  }
}

function createTeamsButton(win) {
  const dialogId = ensureDialogId(win);
  const doc = win.document;
  const primaryDoc = getDialogDoc(win);

  clearObserver(win);
  log(`Attempting button injection. docHref=${doc?.location?.href || "unknown"} primaryDocHref=${primaryDoc?.location?.href || "unknown"}`);
  if (createTeamsButtonInDoc(doc, win, dialogId)) {
    return;
  }
  if (primaryDoc !== doc && createTeamsButtonInDoc(primaryDoc, win, dialogId)) {
    return;
  }

  const ObserverClass = win.MutationObserver || win.WebKitMutationObserver;
  if (!ObserverClass) {
    log("MutationObserver not available; skipping delayed injection.");
    return;
  }

  const observer = new ObserverClass(() => {
    if (createTeamsButtonInDoc(doc, win, dialogId)) {
      clearObserver(win);
      return;
    }
    if (primaryDoc !== doc && createTeamsButtonInDoc(primaryDoc, win, dialogId)) {
      clearObserver(win);
    }
  });

  observer.observe(doc.documentElement, { childList: true, subtree: true });
  if (primaryDoc !== doc) {
    observer.observe(primaryDoc.documentElement, { childList: true, subtree: true });
  }
  win.__teamsObserver = observer;
  win.__teamsObserverTimer = win.setTimeout(() => {
    log("MutationObserver timeout; stopping delayed injection.");
    clearObserver(win);
  }, OBSERVER_TIMEOUT_MS);
}

function ensureDialog(win) {
  if (isMainWindow(win)) {
    attachToMainWindow(win);
    return;
  }
  if (!isEventDialog(win)) {
    return;
  }

  const readyState = win?.document?.readyState || "unknown";
  const windowType = win?.document?.documentElement?.getAttribute("windowtype") || "unknown";
  if (readyState === "complete" || readyState === "interactive") {
    log(`Event dialog ready (state=${readyState}, windowtype=${windowType}), attempting to inject Teams button.`);
    createTeamsButton(win);
    return;
  }

  win.addEventListener(
    "load",
    () => {
      const loadedWindowType = win?.document?.documentElement?.getAttribute("windowtype") || "unknown";
      log(`Event dialog loaded (windowtype=${loadedWindowType}), attempting to inject Teams button.`);
      createTeamsButton(win);
    },
    { once: true }
  );
}

function attachToExistingWindows() {
  log("Scanning existing windows.");
  const enumerator = Services.wm.getEnumerator(null);
  while (enumerator.hasMoreElements()) {
    const win = enumerator.getNext();
    log(`Seen window: ${describeWindow(win)}`);
    if (isEventDialog(win)) {
      log("Existing event dialog found, attempting to inject Teams button.");
      createTeamsButton(win);
    } else if (isMainWindow(win)) {
      attachToMainWindow(win);
    }
  }
}

function registerWindowListener() {
  if (windowListenerRegistered) {
    return;
  }
  windowListenerRegistered = true;

  if (!Services?.wm) {
    log("Services.wm unavailable; window listener not registered.");
    return;
  }

  windowListener = {
    onOpenWindow(xulWindow) {
      const win = xulWindow.docShell.domWindow;
      log(`Window opened: ${describeWindow(win)}`);
      win.addEventListener(
        "load",
        () => {
          log(`Window load fired: ${describeWindow(win)}`);
          ensureDialog(win);
        },
        { once: true }
      );
    },
    onCloseWindow(xulWindow) {
      const win = xulWindow.docShell.domWindow;
      for (const [dialogId, target] of dialogTargets) {
        if (target.win === win) {
          dialogTargets.delete(dialogId);
        }
      }
      clearObserver(win);
    },
    onWindowTitleChange() {}
  };

  Services.wm.addListener(windowListener);
}

// Sanitizes the Teams invitation HTML (drops scripts, forms, media, event
// handlers, unsafe URLs and <style> elements). Returns null on failure.
function sanitizeInvitationHtml(editorDoc, html) {
  try {
    const nsIParserUtils = Components.interfaces.nsIParserUtils;
    const parserUtils = Components.classes["@mozilla.org/parserutils;1"].getService(nsIParserUtils);
    const flags = nsIParserUtils.SanitizerAllowStyle |
      nsIParserUtils.SanitizerDropForms |
      nsIParserUtils.SanitizerDropMedia;
    const fragment = parserUtils.parseFragment(html, flags, false, null, editorDoc.body);
    fragment.querySelectorAll("style").forEach(node => node.remove());
    return fragment;
  } catch (err) {
    log(`Sanitizing invitation HTML failed: ${err}`);
    return null;
  }
}

function insertJoinInfoInDialog(doc, joinUrl, label, descriptionHtml) {
  const editor = doc.getElementById("item-description");
  if (editor?.contentDocument?.body) {
    const body = editor.contentDocument.body;
    const text = body.textContent || "";
    const invitation = descriptionHtml && sanitizeInvitationHtml(editor.contentDocument, descriptionHtml);
    if (invitation) {
      body.appendChild(invitation);
    } else if (!text.includes(joinUrl)) {
      const p = editor.contentDocument.createElement("p");
      p.textContent = `${label || "Teams meeting"}: ${joinUrl}`;
      body.appendChild(p);
    }
  }

  const location = doc.getElementById("item-location");
  if (location && !location.value) {
    location.value = joinUrl;
  }
}

function showError(win, message) {
  try {
    Services.prompt.alert(win, "Teams meeting", message);
  } catch (err) {
    Services.prompt.alert(null, "Teams meeting", message);
  }
}

const TeamsDialogAPI = class extends ExtensionCommon.ExtensionAPI {
  getAPI(context) {
    teamsIconUrl = context.extension.baseURI.resolve("icons/button.svg");
    log("teamsDialog API initialized.");
    return {
      teamsDialog: {
        register: () => {
          log("teamsDialog.register called.");
          registerWindowListener();
          attachToExistingWindows();
        },
        setDebug: ({ enabled }) => {
          debugEnabled = Boolean(enabled);
          log(`Debug logging ${debugEnabled ? "enabled" : "disabled"}.`);
        },
        insertJoinInfo: ({ dialogId, joinUrl, label, descriptionHtml }) => {
          const doc = dialogTargets.get(dialogId)?.getDoc();
          if (doc) {
            insertJoinInfoInDialog(doc, joinUrl, label, descriptionHtml);
          }
        },
        showError: ({ dialogId, message }) => {
          showError(dialogTargets.get(dialogId)?.win, message);
        },
        setButtonState: ({ dialogId, disabled }) => {
          updateButtonState(dialogId, disabled);
        },
        setAllButtonState: ({ disabled }) => {
          for (const dialogId of [...dialogTargets.keys()]) {
            updateButtonState(dialogId, disabled);
          }
        },
        onTeamsButtonClick: new ExtensionCommon.EventManager({
          context,
          name: "teamsDialog.onTeamsButtonClick",
          register(fire) {
            eventFire = fire;
            return () => {
              eventFire = null;
            };
          }
        }).api()
      }
    };
  }

  onShutdown(isAppShutdown) {
    eventFire = null;
    if (windowListenerRegistered) {
      Services.wm.removeListener(windowListener);
      windowListener = null;
      windowListenerRegistered = false;
    }
    if (isAppShutdown || !Services?.wm) {
      return;
    }
    // Disable/update/uninstall: the main window stays open, so remove the
    // injected buttons and tab monitors instead of leaving dead ones behind.
    const enumerator = Services.wm.getEnumerator(null);
    while (enumerator.hasMoreElements()) {
      detachFromWindow(enumerator.getNext());
    }
    dialogTargets.clear();
  }
};

var teamsDialog = TeamsDialogAPI;
