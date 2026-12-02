export const CATEGORY = "VISD";
export const SIGNATURE_KEY = "visd.signature";

export function isVisd(name) {
  return typeof name === "string" && name.toUpperCase() === CATEGORY;
}

export function officeCall(callbackApi) {
  return new Promise((resolve, reject) => {
    callbackApi((result) => {
      if (result.status === Office.AsyncResultStatus.Succeeded) {
        resolve(result.value);
      } else {
        reject(new Error(result.error?.message || "Outlook could not complete the request."));
      }
    });
  });
}
