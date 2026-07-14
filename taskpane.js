/* global Office */

function escapeHtml(value) {
  return String(value)
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&#039;");
}

Office.onReady((info) => {
  const button = document.getElementById("createDraft");
  const invoiceInput = document.getElementById("invoiceNumber");
  const isinInput = document.getElementById("isin");
  const status = document.getElementById("status");

  if (info.host !== Office.HostType.Outlook) {
    status.textContent = "Open this add-in inside Outlook.";
    return;
  }

  button.disabled = false;

  button.addEventListener("click", () => {
    const invoiceNumber = invoiceInput.value.trim();
    const isin = isinInput.value.trim().toUpperCase();

    if (!invoiceNumber) {
      status.textContent = "Enter the invoice number.";
      invoiceInput.focus();
      return;
    }

    if (!isin) {
      status.textContent = "Enter the ISIN.";
      isinInput.focus();
      return;
    }

    const htmlBody =
      "<p>Hi team,</p>" +
      "<p>Please invoice " + escapeHtml(invoiceNumber) + ".</p>" +
      "<p>Thanks in advance.</p>";

    try {
      Office.context.mailbox.displayNewMessageForm({
        toRecipients: ["finance@gentwo.com"],
        subject: isin,
        htmlBody: htmlBody
      });
      status.textContent = "Draft opened.";
    } catch (error) {
      status.textContent = "Could not open the draft: " + error.message;
    }
  });
});
