import { acquireToken, originalHasVisd } from "./graph.js";
import { officeCall, SIGNATURE_KEY } from "./outlook.js";

async function applyVisdOnReply(event) {
  try {
    const { mailbox, roamingSettings } = Office.context;
    const item = mailbox.item;
    const signature = roamingSettings.get(SIGNATURE_KEY);
    if (!signature?.text && !signature?.html) return;

    const { composeType, coercionType } = await officeCall((done) => item.getComposeTypeAsync(done));
    if (composeType !== Office.MailboxEnums.ComposeType.Reply || !item.inReplyTo) return;

    const id = item.inReplyTo.trim();
    if (!id) return;
    const messageId = id.startsWith("<") && id.endsWith(">") ? id : "<" + id + ">";
    if (!await originalHasVisd(messageId, await acquireToken())) return;

    const useHtml = coercionType === Office.CoercionType.Html && Boolean(signature.html);
    const content = useHtml ? signature.html : signature.text;
    if (!content) return;
    await officeCall((done) => item.body.setSignatureAsync(content, {
      coercionType: useHtml ? Office.CoercionType.Html : Office.CoercionType.Text,
    }, done));
  } catch {
    // Let Outlook keep its default signature if the category check or replacement fails.
    console.warn("VISD could not complete the reply signature check.");
  } finally {
    event.completed();
  }
}

// The HTML runtime on Mac loads Office.js. The event handler owns its initialization.
if (typeof document !== "undefined") Office.onReady();
Office.actions.associate("applyVisdOnReply", applyVisdOnReply);
