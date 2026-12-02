import { acquireToken } from "./graph.js";
import { officeCall, SIGNATURE_KEY } from "./outlook.js";
import { cleanSignatureHtml } from "./signature.js";

const element = (id) => document.getElementById(id);
const editor = element("signature");
const save = element("save");
const signatureStatus = element("signature-status");
const connect = element("connect");
const connectionStatus = element("connection-status");

function init() {
  const settings = Office.context.roamingSettings;
  const signature = settings.get(SIGNATURE_KEY);
  if (signature?.html) {
    editor.innerHTML = cleanSignatureHtml(signature.html);
  } else {
    editor.innerText = signature?.text || "";
  }

  editor.addEventListener("paste", (event) => {
    event.preventDefault();
    const clipboard = event.clipboardData;
    const html = cleanSignatureHtml(clipboard?.getData("text/html") || "");
    if (html) {
      document.execCommand("insertHTML", false, html);
    } else {
      document.execCommand("insertText", false, clipboard?.getData("text/plain") || "");
    }
  });
  editor.addEventListener("drop", (event) => event.preventDefault());

  save.addEventListener("click", async () => {
    const text = editor.innerText.trim();
    const html = cleanSignatureHtml(editor.innerHTML);
    const signature = { text, html };
    const hasContent = Boolean(text || editor.querySelector("img"));
    if (new TextEncoder().encode(JSON.stringify(signature)).length > 28_000) {
      signatureStatus.textContent = "The signature is too large. Shorten it and try again.";
      return;
    }
    const previous = settings.get(SIGNATURE_KEY);
    save.disabled = true;
    try {
      if (hasContent) settings.set(SIGNATURE_KEY, signature);
      else settings.remove(SIGNATURE_KEY);
      await officeCall((done) => settings.saveAsync(done));
      signatureStatus.textContent = hasContent ? "VISD signature saved." : "VISD signature cleared.";
    } catch {
      if (previous) settings.set(SIGNATURE_KEY, previous);
      else settings.remove(SIGNATURE_KEY);
      signatureStatus.textContent = "Outlook couldn’t save the signature. Please try again.";
    } finally {
      save.disabled = false;
    }
  });

  if (VISD_CONFIG.clientId) {
    connect.addEventListener("click", async () => {
      connect.disabled = true;
      connectionStatus.textContent = "Connecting…";
      try {
        await acquireToken(true);
        connectionStatus.textContent = "Microsoft 365 connected.";
      } catch {
        connectionStatus.textContent = "Couldn’t connect. Check the Microsoft 365 account and app permissions.";
      } finally {
        connect.disabled = false;
      }
    });
  } else {
    connect.disabled = true;
    connectionStatus.textContent = "The add-in needs a Microsoft Entra application ID. See the setup guide.";
  }

  element("startup").hidden = true;
  element("workspace").hidden = false;
}

Office.onReady(({ host }) => {
  if (host === Office.HostType.Outlook) init();
});
