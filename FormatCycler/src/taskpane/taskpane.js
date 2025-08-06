/*
 * Copyright (c) Microsoft Corporation. All rights reserved. Licensed under the MIT license.
 * See LICENSE in the project root for license information.
 */

/* global document, Office */

let colorCycle = [];

Office.onReady((info) => {
  if (info.host === Office.HostType.Excel) {
    document.getElementById("sideload-msg").style.display = "none";
    document.getElementById("app-body").style.display = "flex";

    // Load saved settings
    loadSettings();

    // Add event listeners
    document.getElementById("add-fill-color").addEventListener("click", addColor);
    document.getElementById("save-settings").addEventListener("click", saveSettings);
  }
});

function loadSettings() {
  colorCycle = Office.context.document.settings.get("fillColorCycle") || [];
  renderColorCycle();
}

function saveSettings() {
  Office.context.document.settings.set("fillColorCycle", colorCycle);
  Office.context.document.settings.saveAsync((result) => {
    if (result.status === Office.AsyncResultStatus.Succeeded) {
      console.log("Settings saved successfully.");
    } else {
      console.error("Failed to save settings: " + result.error.message);
    }
  });
}

function renderColorCycle() {
  const cycleList = document.getElementById("fill-color-cycle");
  cycleList.innerHTML = "";

  colorCycle.forEach((color, index) => {
    const colorItem = document.createElement("div");
    colorItem.className = "color-item";

    const colorPreview = document.createElement("div");
    colorPreview.className = "color-preview";
    colorPreview.style.backgroundColor = color;

    const colorValue = document.createElement("span");
    colorValue.textContent = color;

    const removeButton = document.createElement("button");
    removeButton.className = "remove-color ms-Button ms-Button--icon";
    removeButton.innerHTML = '<i class="ms-Icon ms-Icon--Delete"></i>';
    removeButton.addEventListener("click", () => {
      removeColor(index);
    });

    colorItem.appendChild(colorPreview);
    colorItem.appendChild(colorValue);
    colorItem.appendChild(removeButton);
    cycleList.appendChild(colorItem);
  });
}

function addColor() {
  const newColorInput = document.getElementById("new-fill-color");
  const newColor = newColorInput.value;
  if (newColor) {
    colorCycle.push(newColor);
    renderColorCycle();
  }
}

function removeColor(index) {
  colorCycle.splice(index, 1);
  renderColorCycle();
}
