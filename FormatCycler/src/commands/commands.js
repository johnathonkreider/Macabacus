/*
 * Copyright (c) Microsoft Corporation. All rights reserved. Licensed under the MIT license.
 * See LICENSE in the project root for license information.
 */

/* global Office */

Office.onReady(() => {
  // If needed, Office.js is ready to be called.
});

/**
 * Shows a notification when the add-in command is executed.
 * @param event
 */
const defaultColorCycle = ["#FFFF00", "#00FF00", "#FF0000", null]; // Yellow, Green, Red, No Fill

async function cycleFillColor(event) {
  try {
    await Excel.run(async (context) => {
      const settings = Office.context.document.settings;
      const colorCycle = settings.get("fillColorCycle") || defaultColorCycle;

      if (colorCycle.length === 0) {
        // No custom cycle defined, do nothing.
        event.completed();
        return;
      }

      const range = context.workbook.getSelectedRange();
      range.load("format/fill");

      await context.sync();

      const currentFill = range.format.fill;
      const currentColor = currentFill.color;

      let nextColorIndex = 0;
      if (currentColor) {
        const currentIndex = colorCycle.indexOf(currentColor);
        if (currentIndex !== -1) {
          nextColorIndex = (currentIndex + 1) % colorCycle.length;
        }
      }

      const nextColor = colorCycle[nextColorIndex];
      if (nextColor) {
        range.format.fill.color = nextColor;
      } else {
        range.format.fill.clear();
      }

      await context.sync();
    });
  } catch (error) {
    console.error(error);
  }

  event.completed();
}

// Register the function with Office.
Office.actions.associate("cycleFillColor", cycleFillColor);
