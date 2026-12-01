// Contains logic to handle context buttons
/* global document, Office, navigator */

import type { Op } from "quill";
import { focusEditor, quill } from "./editor";
import { getIdentifiers, getSettings } from "./officeData";

// Text element showing when the current note was last edited
const lastEditedNotice: HTMLParagraphElement = document.getElementById("lastEditedNotice") as HTMLParagraphElement;

const contextButtons = {
  mail: document.getElementById("emailContextButton"),
  sender: document.getElementById("senderContextButton"),
  conversation: document.getElementById("conversationContextButton"),
};
let activeContext;

export function setupContextButtons(): void {
  for (const [key, button] of Object.entries(contextButtons)) {
    button.addEventListener("click", async () => {
      await switchToContext(key);
    });
  }
}

export function getActiveContext(): string {
  return activeContext;
}

export async function switchToContext(
  context: string,
  itemId?: string,
  settings?: Office.RoamingSettings
): Promise<void> {
  if (context === activeContext) {
    return;
  }
  setActiveContext(context);
  await loadNoteForContext(context, itemId, settings);
}

function setActiveContext(context: string) {
  const button = contextButtons[context];
  if (!button) {
    throw new Error("Invalid context");
  }

  for (const [key, value] of Object.entries(contextButtons)) {
    if (key === context) {
      value.classList.add("active");
    } else {
      value.classList.remove("active");
    }
  }

  activeContext = context;
}

async function loadNoteForContext(
  context: string,
  itemId?: string,
  settings?: Office.RoamingSettings
) {
  if (!settings) {
    settings = getSettings();
  }

  if (!itemId) {
    const identifiers = getIdentifiers();
    switch (context) {
      case "mail":
        itemId = identifiers.mailId;
        break;
      case "sender":
        itemId = identifiers.senderId;
        break;
      case "conversation":
        itemId = identifiers.conversationId;
        break;
      default:
        throw new Error("Invalid context");
    }
  }

  const allNotes = await settings.get("notes");

  const noteContents: { ops: Op[] } | undefined = allNotes[itemId]?.noteContents;
  // Legacy notes can contain embeds that are no longer registered in the editor
  quill.setContents(noteContents?.ops.filter((op) => typeof op.insert === "string") ?? []);

  updateLastEditedNotice(itemId, allNotes);

  focusEditor();
}

export function updateLastEditedNotice(itemId: string, allNotes: any): void {
  let lastEdited = allNotes[itemId]?.lastEdited ?? null;

  if (lastEdited) {
    const date: any = new Date(lastEdited);
    const now: any = new Date();
    const today: any = new Date();
    const yesterday: any = new Date(today);
    yesterday.setDate(today.getDate() - 1);

    const minuteDiff = Math.floor((now - date) / (1000 * 60));
    const hourDiff = Math.floor((now - date) / (1000 * 60 * 60));
    const dayDiff = Math.floor((now - date) / (1000 * 60 * 60 * 24));

    let formattedDate;
    if (minuteDiff < 1) {
      formattedDate = "Just now";
    } else if (hourDiff === 0) {
      formattedDate = "Less than an hour ago";
    } else if (date.toDateString() === today.toDateString()) {
      formattedDate = "Today";
    } else if (date.toDateString() === yesterday.toDateString()) {
      formattedDate = "Yesterday";
    } else if (dayDiff < 7) {
      formattedDate = date.toLocaleDateString(navigator.language, { weekday: "long", month: "long", day: "numeric" });
    } else {
      formattedDate = date.toLocaleDateString(navigator.language, {
        year: "numeric",
        month: "long",
        day: "numeric",
      });
    }

    lastEditedNotice.innerHTML = `<i>Last edited: ${formattedDate}</i>`;
  } else {
    lastEditedNotice.innerText = "";
  }
}
