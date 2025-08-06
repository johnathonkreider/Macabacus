# Format Cycler Excel Add-in

## Overview

Format Cycler is an Excel add-in that allows you to create custom cycles of cell formatting and apply them with a keyboard shortcut. This is useful for quickly applying a sequence of formats to cells, such as highlighting cells with different colors.

## Features

*   **Customizable Format Cycles:** Define your own cycles of formats for cell fill colors.
*   **Keyboard Shortcut:** Apply the next format in the cycle with a simple keyboard shortcut (`Ctrl+Shift+C`).
*   **Task Pane UI:** A user-friendly task pane for creating and managing your format cycles.
*   **Persistent Settings:** Your custom format cycles are saved with the Excel document.

## Prerequisites

*   [Node.js](https://nodejs.org/) (which includes npm)

## Installation

1.  **Clone the repository:**
    ```bash
    git clone <repository_url>
    ```

2.  **Navigate to the project directory:**
    ```bash
    cd FormatCycler
    ```

3.  **Install the dependencies:**
    ```bash
    npm install
    ```

4.  **Start the development server:**
    ```bash
    npm start
    ```
    This will start a local web server to host the add-in.

5.  **Sideload the add-in in Excel:**
    *   Open Excel and go to **Insert > My Add-ins**.
    *   In the Office Add-ins dialog, click on **Manage My Add-ins > Upload My Add-in**.
    *   Browse to the `FormatCycler` project directory and select the `manifest.xml` file.
    *   The "Format Cycler" add-in will now appear in the **Home** tab of the Excel ribbon.

## Usage

1.  **Open the Task Pane:**
    *   Click on the "Show Task Pane" button in the "Commands Group" on the **Home** tab of the ribbon.

2.  **Customize the Fill Color Cycle:**
    *   The task pane will show the UI for customizing the cell fill color cycle.
    *   Use the color picker to choose a color and click "Add Color" to add it to the cycle.
    *   You can add multiple colors to the cycle.
    *   Click the "Save Settings" button to save your custom cycle. The settings are saved with the current document.

3.  **Use the Keyboard Shortcut:**
    *   Select one or more cells in the worksheet.
    *   Press `Ctrl+Shift+C` to apply the next color in your custom cycle to the selected cells.
    *   Press the shortcut again to apply the next color in the cycle.
    *   If you have not defined a custom cycle, a default cycle of Yellow, Green, and Red will be used.
