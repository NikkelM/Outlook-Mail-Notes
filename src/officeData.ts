// This file contains handlers for data the add-in gets from the Office API
/* global Office */

import { DEFAULT_ADDIN_CATEGORIES } from "./constants";

export function getIdentifiers() {
  // Get references to the mailbox and the current item
  let mailbox: Office.Mailbox = Office.context.mailbox;

  // The item.itemId changes if the item is moved to a different folder
  // We use the item.conversationId instead and append the creation date of the mail
  const uniqueMailId = mailbox.item.conversationId + "_" + new Date(mailbox.item.dateTimeCreated).toISOString();

  // Return the identifiers as an object
  return {
    mailId: uniqueMailId,
    senderId: mailbox.item.from.emailAddress,
    conversationId: mailbox.item.conversationId,
    itemSubject: mailbox.item.subject,
    itemNormalizedSubject: mailbox.item.normalizedSubject,
  };
}

export function getSettings() {
  // All notes are saved in the 'settings' object
  return Office.context.roamingSettings;
}

export function officeCall<T>(
  start: (callback: (result: Office.AsyncResult<T>) => void) => void
): Promise<T> {
  return new Promise((resolve, reject) => {
    start((result) => {
      if (result.status === Office.AsyncResultStatus.Succeeded) {
        resolve(result.value);
      } else {
        const error = new Error(result.error.message);
        error.name = result.error.name;
        reject(error);
      }
    });
  });
}

export async function getMasterCategories(): Promise<Office.CategoryDetails[]> {
  const categories = await officeCall<Office.CategoryDetails[]>((callback) =>
    Office.context.mailbox.masterCategories.getAsync(callback)
  );
  return categories ?? [];
}

export async function setupCategoryMasterList(): Promise<void> {
  const settings = getSettings();
  let userAddInCategories: Record<string, Office.CategoryDetails> = settings.get("addinCategories");
  if (!userAddInCategories) {
    settings.set("addinCategories", DEFAULT_ADDIN_CATEGORIES);
    settings.saveAsync();
    userAddInCategories = DEFAULT_ADDIN_CATEGORIES;
  }

  const masterCategories = await getMasterCategories();
  const knownNames = new Set(masterCategories.map((category) => category.displayName));
  const categoriesToAdd = Object.values(userAddInCategories).filter(({ displayName }) => {
    if (knownNames.has(displayName)) {
      return false;
    }

    knownNames.add(displayName);
    return true;
  });

  if (categoriesToAdd.length > 0) {
    await officeCall<void>((callback) =>
      Office.context.mailbox.masterCategories.addAsync(categoriesToAdd, callback)
    );
  }
}
