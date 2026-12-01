// Contains all logic concerning the settings menu
/* global document, Office, console, setTimeout */

import { ADDIN_VERSION } from "./version";
import { CATEGORY_COLORS, IS_IE } from "./constants";
import { focusEditor, manageNoteCategories } from "./editor";
import { getSettings, getIdentifiers, getMasterCategories, officeCall } from "./officeData";

type CategorySettings = Record<string, Office.CategoryDetails>;

let updatingCategory = false;

export async function setupApplicationSettings() {
  const settings = getSettings();

  setupSettingsButtonAndVersionNumber();
  await setupCategoryDropdowns(settings);

  setupCategoryCustomization(settings);
}

function setupSettingsButtonAndVersionNumber() {
  const settingsButton = document.getElementById("settingsButton");
  const settingsContentDiv = document.getElementById("settingsContentDiv");
  const dynamicSettingsFooter = document.getElementById("dynamicSettingsFooter");

  // Get the current version number
  const versionNumber = document.getElementById("versionNumber");
  versionNumber.textContent = `v${ADDIN_VERSION}`;

  // Toggle the settings menu and the dynamic footer content when the settings button is clicked
  settingsButton.addEventListener("click", () => {
    if (!settingsContentDiv.classList.contains("show")) {
      settingsContentDiv.style.pointerEvents = "all";

      settingsContentDiv.classList.toggle("show");
      dynamicSettingsFooter.classList.toggle("show");

      settingsContentDiv.style.animation = "fadeIn 0.5s forwards";
      dynamicSettingsFooter.style.animation = "fadeIn 0.5s forwards";
    } else {
      settingsContentDiv.style.pointerEvents = "none";
      focusEditor();

      settingsContentDiv.style.animation = "fadeOut 0.5s forwards";
      dynamicSettingsFooter.style.animation = "fadeOut 0.5s forwards";

      setTimeout(() => {
        settingsContentDiv.classList.toggle("show");
        dynamicSettingsFooter.classList.toggle("show");
      }, 500);
    }
  });
}

function setupCategoryCustomization(settings: Office.RoamingSettings) {
  const addinCategories: CategorySettings = settings.get("addinCategories");
  showRelevantCustomization(settings);
  setupCategoryNameInputs(settings, addinCategories);
  setupCategoryColorPicker(settings, addinCategories);
}

async function showRelevantCustomization(settings: Office.RoamingSettings) {
  const categoryNamesInputsDiv = document.getElementById("categoryNamesInputsDiv") as HTMLDivElement;
  const generalCategoryCustomization = document.getElementById("generalCategoryCustomization") as HTMLDivElement;
  const messageCategoryCustomization = document.getElementById("messageCategoryCustomization") as HTMLDivElement;
  const conversationCategoryCustomization = document.getElementById(
    "conversationCategoryCustomization"
  ) as HTMLDivElement;
  const senderCategoryCustomization = document.getElementById("senderCategoryCustomization") as HTMLDivElement;

  const messageCategories = await settings.get("messageCategories");
  const categoryContexts = await settings.get("categoryContexts");

  // By default, hide all customization options
  generalCategoryCustomization.classList.add("removed");
  messageCategoryCustomization.classList.add("removed");
  conversationCategoryCustomization.classList.add("removed");
  senderCategoryCustomization.classList.add("removed");
  categoryNamesInputsDiv.classList.add("removed");

  switch (messageCategories) {
    case "mailNotes":
      generalCategoryCustomization.classList.remove("removed");
      messageCategoryCustomization.classList.add("removed");
      conversationCategoryCustomization.classList.add("removed");
      senderCategoryCustomization.classList.add("removed");
      categoryNamesInputsDiv.classList.remove("removed");
      break;
    case "unique":
      categoryNamesInputsDiv.classList.remove("removed");
      if (categoryContexts === "all") {
        messageCategoryCustomization.classList.remove("removed");
        conversationCategoryCustomization.classList.remove("removed");
        senderCategoryCustomization.classList.remove("removed");
      } else if (categoryContexts === "messagesConversations") {
        messageCategoryCustomization.classList.remove("removed");
        conversationCategoryCustomization.classList.remove("removed");
        senderCategoryCustomization.classList.add("removed");
      } else if (categoryContexts === "messages") {
        messageCategoryCustomization.classList.remove("removed");
        conversationCategoryCustomization.classList.add("removed");
        senderCategoryCustomization.classList.add("removed");
      } else {
        throw new Error("Invalid category context");
      }
      break;
    case "noCategories":
      break;
    default:
      throw new Error("Invalid message categories");
  }
}

async function setupCategoryDropdowns(settings: Office.RoamingSettings) {
  const categoryDropdownsDiv = document.getElementById("categoryDropdownsDiv") as HTMLDivElement;
  const messageCategoriesDropdown = categoryDropdownsDiv.children.namedItem(
    "messageCategoriesDropdown"
  ) as HTMLSelectElement;
  const categoryContextsDropdown = categoryDropdownsDiv.children.namedItem(
    "categoryContextsDropdown"
  ) as HTMLSelectElement;

  // Set the message categories dropdown to the saved setting
  const savedMessageCategories = await settings.get("messageCategories");
  if (savedMessageCategories) {
    messageCategoriesDropdown.value = savedMessageCategories;
    if (savedMessageCategories === "noCategories") {
      categoryContextsDropdown.classList.add("removed");
    }
  } else {
    messageCategoriesDropdown.value = "mailNotes";
    settings.set("messageCategories", "mailNotes");
    settings.saveAsync();
  }

  // Set the category context dropdown to the saved setting
  const savedCategoryContexts = await settings.get("categoryContexts");
  if (savedCategoryContexts) {
    categoryContextsDropdown.value = savedCategoryContexts;
  } else {
    categoryContextsDropdown.value = "all";
    settings.set("categoryContexts", "all");
    settings.saveAsync();
  }

  const allNotes = await settings.get("notes");
  const { mailId, senderId, conversationId } = getIdentifiers();

  // If the user changes the message categories dropdown
  messageCategoriesDropdown.addEventListener("change", function () {
    const selectedCategory = messageCategoriesDropdown.value;

    // Hide the category context dropdown if the user selects "No Categories"
    if (selectedCategory === "noCategories") {
      categoryContextsDropdown.classList.add("removed");
    } else {
      categoryContextsDropdown.classList.remove("removed");
    }

    // Save the selected setting to the Office Roaming Settings
    settings.set("messageCategories", selectedCategory);
    settings.saveAsync();

    showRelevantCustomization(settings);

    // Update the categories live
    manageNoteCategories(allNotes[mailId], allNotes[conversationId], allNotes[senderId]);
  });

  // If the user changes the category context dropdown
  categoryContextsDropdown.addEventListener("change", function () {
    const selectedContext = categoryContextsDropdown.value;

    // Save the selected setting to the Office Roaming Settings
    settings.set("categoryContexts", selectedContext);
    settings.saveAsync();

    showRelevantCustomization(settings);

    // Update the categories live
    manageNoteCategories(allNotes[mailId], allNotes[conversationId], allNotes[senderId]);
  });
}

function setupCategoryNameInputs(
  settings: Office.RoamingSettings,
  addinCategories: CategorySettings
) {
  // Get the category input elements
  const categoryInputs: NodeListOf<HTMLInputElement> = document.querySelectorAll(".category-input");

  categoryInputs.forEach((categoryInput) => {
    // The key in the settings object is the same as the id of the input minus the 'NameInput' suffix
    const inputId = categoryInput.id.slice(0, -9);

    // Set the input value to the saved setting
    categoryInput.value = addinCategories[inputId].displayName;

    // If the user changes the category name input, update the master category list
    categoryInput.addEventListener("change", async function () {
      const displayName = categoryInput.value.trim();
      if (displayName === addinCategories[inputId].displayName) {
        categoryInput.value = displayName;
        return;
      }

      categoryInput.disabled = true;
      try {
        await updateCategorySetting(settings, addinCategories, inputId, {
          displayName,
          color: addinCategories[inputId].color,
        });
      } catch (error) {
        console.error("Renaming Outlook category failed:", error);
      } finally {
        categoryInput.value = addinCategories[inputId].displayName;
        categoryInput.disabled = false;
      }
    });
  });
}

function setupCategoryColorPicker(
  settings: Office.RoamingSettings,
  addinCategories: CategorySettings
) {
  if (IS_IE) {
    console.log("Customizing category colours is not supported in Internet Explorer.");
    return;
  }

  // Get the category input elements
  const categoryInputs: NodeListOf<HTMLInputElement> = document.querySelectorAll(".category-input");

  categoryInputs.forEach((categoryInput) => {
    // The key in the settings object is the same as the id of the input minus the 'NameInput' suffix
    const inputId = categoryInput.id.slice(0, -9);

    // Create a color picker container
    const colorPicker = document.createElement("div");
    colorPicker.classList.add("color-picker");

    // Create a color picker button
    const colorPickerButton = document.createElement("button");
    colorPickerButton.classList.add("color-picker-button");
    colorPickerButton.title = "Select a color";
    colorPicker.appendChild(colorPickerButton);
    colorPickerButton.style.backgroundColor = CATEGORY_COLORS.find(
      (c) => c.preset === addinCategories[inputId].color
    ).value;

    // Create a dropdown
    const colorPickerDropdown = document.createElement("div");
    colorPickerDropdown.classList.add("color-picker-dropdown");
    colorPickerDropdown.style.display = "none";

    // Create the grid within the dropdown
    const colorPickerGrid = document.createElement("div");
    colorPickerGrid.classList.add("color-picker-grid");

    // Loop through the colors and create a color picker cell element for each color
    CATEGORY_COLORS.forEach((color) => {
      const colorPickerCell = document.createElement("div");
      colorPickerCell.classList.add("color-picker-cell");
      colorPickerCell.style.backgroundColor = color.value;
      colorPickerCell.title = color.name;

      // If this color is the active color, add the .active-color class
      if (color.preset === addinCategories[inputId].color) {
        colorPickerCell.classList.add("active-color");
      }

      colorPickerCell.addEventListener("click", async function () {
        // Hide the dropdown
        colorPickerDropdown.style.display = "none";

        if (color.preset === addinCategories[inputId].color) {
          return;
        }

        colorPickerButton.disabled = true;
        try {
          await updateCategorySetting(settings, addinCategories, inputId, {
            displayName: addinCategories[inputId].displayName,
            color: color.preset,
          });
        } catch (error) {
          console.error("Changing Outlook category color failed:", error);
          return;
        } finally {
          colorPickerButton.disabled = false;
        }

        colorPickerButton.style.backgroundColor = color.value;
        colorPickerGrid.querySelector(".active-color")?.classList.remove("active-color");
        colorPickerCell.classList.add("active-color");
      });

      colorPickerGrid.appendChild(colorPickerCell);
    });

    colorPickerDropdown.appendChild(colorPickerGrid);
    colorPicker.appendChild(colorPickerDropdown);

    // Insert the color picker after the category input
    categoryInput.parentNode.insertBefore(colorPicker, categoryInput.nextSibling);

    // Add an event listener to the button
    colorPickerButton.addEventListener("click", () => {
      // Toggle the display of the dropdown
      if (colorPickerDropdown.style.display === "none") {
        colorPickerDropdown.style.display = "block";
      } else {
        colorPickerDropdown.style.display = "none";
      }
      // While it is open, clicking anywhere not in the dropdown will close it
      document.addEventListener("click", function closeDropdown(event: any) {
        if (!colorPicker.contains(event.target)) {
          colorPickerDropdown.style.display = "none";
          document.removeEventListener("click", closeDropdown);
        }
      });
    });
  });
}

async function updateCategorySetting(
  settings: Office.RoamingSettings,
  addinCategories: CategorySettings,
  id: string,
  newCategory: Office.CategoryDetails
): Promise<void> {
  if (!newCategory.displayName || newCategory.displayName.length > 255) {
    throw new Error("Outlook category names must contain between 1 and 255 characters.");
  }
  if (updatingCategory) {
    throw new Error("Another Outlook category update is in progress.");
  }

  updatingCategory = true;
  try {
    const oldName = addinCategories[id].displayName;
    const renamed = oldName !== newCategory.displayName;
    const masterCategories = Office.context.mailbox.masterCategories;
    const oldCategory = (await getMasterCategories()).find(
      ({ displayName }) => displayName === oldName
    );
    const addToMasterList = (category: Office.CategoryDetails) =>
      officeCall<void>((callback) => masterCategories.addAsync([category], callback));

    // Outlook can only change a category's color by replacing its master-list entry
    if (!renamed && oldCategory && oldCategory.color !== newCategory.color) {
      await officeCall<void>((callback) => masterCategories.removeAsync([oldName], callback));
      try {
        await addToMasterList(newCategory);
      } catch (error) {
        await addToMasterList(oldCategory).catch((restoreError: unknown) => {
          console.error("Restoring Outlook category failed:", restoreError);
        });
        throw error;
      }
    } else if (renamed || !oldCategory) {
      await addToMasterList(newCategory);
    }

    const oldNameStillUsed = Object.entries(addinCategories).some(
      ([key, category]) => key !== id && category.displayName === oldName
    );
    if (renamed && !oldNameStillUsed) {
      try {
        const itemCategories = Office.context.mailbox.item.categories;
        const assigned = await officeCall<Office.CategoryDetails[]>((callback) =>
          itemCategories.getAsync(callback)
        );
        if (assigned?.some(({ displayName }) => displayName === oldName)) {
          await officeCall<void>((callback) => itemCategories.removeAsync([oldName], callback));
        }
        if (oldCategory) {
          await officeCall<void>((callback) => masterCategories.removeAsync([oldName], callback));
        }
      } catch (error) {
        console.error(
          "The new Outlook category was created, but removing the old one failed:",
          error
        );
      }
    }

    addinCategories[id] = newCategory;
    settings.set("addinCategories", addinCategories);
    settings.saveAsync((result) => {
      if (result.status === Office.AsyncResultStatus.Failed) {
        console.error("Saving Outlook category settings failed:", result.error);
      }
    });

    const { mailId, senderId, conversationId } = getIdentifiers();
    const allNotes = settings.get("notes");
    await manageNoteCategories(allNotes[mailId], allNotes[conversationId], allNotes[senderId]);
  } finally {
    updatingCategory = false;
  }
}
