# Microsoft Word – Automatic Image Resizing in Tables

Automatically resize pictures inserted into Microsoft Word table cells while preserving their original aspect ratio. This VBA solution calculates the available cell space and applies a 2-pixel margin to prevent image distortion.

`Click the thumbnail to watch the demo on YouTube.`

[![Watch the video](https://img.youtube.com/vi/3t_mKBBHwAY/maxresdefault.jpg)](https://www.youtube.com/watch?v=3t_mKBBHwAY)

## Repository Contents

| File | Description |
|---|---|
| `autoresizefile.bas` | VBA standard module containing the image-resizing procedure, initialization routines, and automatic resizing toggle functionality. |
| `ThisDocument` | Word event-handling class module responsible for monitoring selection changes and triggering the automatic resizing procedure. |

**Important:** Both components are required. The standard module handles the resizing operations, while `ThisDocument` handles Word application events. Importing only the `.bas` file will not enable automatic picture detection.

## Features

- Automatically detects selected inline pictures when the feature is enabled.
- Checks whether the selected picture is inside a table.
- Calculates available space using the containing table cell's dimensions.
- Maintains the original aspect ratio to prevent image distortion.
- Applies a 2-pixel margin around pictures.
- Centers pictures horizontally and vertically inside table cells.
- Includes an ON/OFF toggle to enable or disable automatic resizing.
- Provides convenient access to the toggle through the Quick Access Toolbar (QAT).
- Works across multiple Word documents on the same computer.
- Uses the global `Normal.dotm` template, eliminating the need to install the code in individual documents.

---

## Setup Instructions

### 1. Open the Normal Template in the VBA Editor

1. Open Microsoft Word.
2. Press `ALT + F11` to launch the Visual Basic for Applications (VBA) Editor.
3. In the Project Explorer, locate **Normal**.
4. Expand **Normal**.
5. Expand **Modules**.
6. Open the existing standard module or prepare to import the provided module.

**Important:** This project uses the existing `Normal.dotm` global template. There is no need to create a separate `.dotm` or `.docm` document.

### 2. Import the VBA Standard Module

1. In the VBA Editor, select the Normal project.
2. Right-click the project.
3. Select **Import File**.
4. Locate and select `autoresizefile.bas`.

Word may create a module named `autoresizefile` after importing the file.

**Note:** If an existing module already contains an older version of this project, avoid importing duplicate copies of the same procedures.

### 3. Configure the ThisDocument Event Handler

The automatic resizing functionality requires an event handler to monitor Word application selection changes.

1. In the Project Explorer, locate **Microsoft Word Objects** under Normal.
2. Double-click **ThisDocument**.
3. Open the provided `ThisDocument` source code.
4. Copy its contents.
5. Paste the code into the Normal template's `ThisDocument` code window.

The event handler is responsible for:

- Initializing the Word application event listener.
- Monitoring selection changes.
- Detecting selected inline pictures.
- Triggering the resizing procedure when an eligible picture is selected.
- Respecting the ON/OFF toggle state.

**Important:** `ThisDocument` is a class module, not a standard module. Do not import it as an ordinary `.bas` module. Its code must be placed in the existing `ThisDocument` object under Normal.

### 4. Save the Normal Template

1. Press `CTRL + S` in the VBA Editor.
2. Close the VBA Editor.
3. If Microsoft Word asks whether you want to save changes to Normal.dotm, select **Save**.

### 5. Restart Microsoft Word

1. Completely close Microsoft Word.
2. Reopen Microsoft Word.
3. Ensure macros are permitted to run.

The startup initialization routine should initialize the event handler when Word loads.

### 6. Enable or Disable Automatic Resizing

Use the toggle button to switch automatic image resizing ON or OFF.

- **ON:** Selecting an eligible inline picture inside a table automatically resizes it to fit the available cell space.
- **OFF:** Automatic resizing is temporarily disabled. Selecting pictures will no longer trigger the resizing procedure.

The toggle allows you to temporarily disable the functionality without removing the VBA code or changing the installation.

### 7. Add the Toggle Button to the Quick Access Toolbar

For convenient access, add the toggle macro to Microsoft Word's Quick Access Toolbar.

1. Open Microsoft Word.
2. Click the small dropdown arrow at the right end of the **Quick Access Toolbar**.
3. Select **More Commands**.
4. Under **Choose commands from**, select **Macros**.
5. Locate the automatic resizing toggle macro.
6. Select the macro and click **Add** to move it to the Quick Access Toolbar.
7. Select the newly added macro under the right-side list.
8. Click **Modify**.
9. Choose an available button icon and, if desired, change its display name.
10. Click **OK** to save the changes.

You can now use the Quick Access Toolbar button to toggle automatic image resizing ON and OFF without opening the VBA Editor.

**Note:** The available icons are limited to the built-in Microsoft Word button gallery. The toggle button's appearance can be customized using the available icons and display names.

### 8. Insert and Select Pictures

1. Open any Word document.
2. Navigate to a table.
3. Insert an inline picture using **Insert → Pictures**.
4. Ensure automatic resizing is ON.
5. Select the inserted picture.

The resizing procedure will automatically fit the picture inside its containing table cell.

---

## How It Works

The resizing procedure calculates the available dimensions inside the table cell after subtracting the specified margins.

It then:

1. Retrieves the selected inline picture.
2. Identifies its containing table cell.
3. Retrieves the cell's width and height.
4. Subtracts the specified margins from both dimensions.
5. Calculates the picture's original aspect ratio.
6. Determines whether width or height is the limiting dimension.
7. Calculates the appropriate picture dimensions.
8. Resizes the picture without distortion.
9. Centers the picture horizontally.
10. Centers the picture vertically.

The event handler monitors Word's selection changes and calls the resizing procedure when an eligible picture is selected. The toggle controls whether this automatic execution is allowed.

---

## Notes and Limitations

- Designed for inline pictures inside Word tables.
- Floating pictures with text wrapping are not supported.
- The picture must be selected for the resizing procedure to execute.
- Pictures outside tables are not supported.
- The script does not crop pictures.
- A 1.5-point margin is applied on each side (approximately 2 pixels at 96 DPI).
- The containing table cell's dimensions determine the maximum available picture size.
- Automatic execution requires both the standard module and the `ThisDocument` event handler.
- The toggle only controls automatic execution; it does not remove or uninstall the VBA components.
- The Quick Access Toolbar button uses one of Microsoft Word's available built-in icons.

## Important: Not Portable

**This implementation is installed locally in Microsoft Word's Normal.dotm template.**

The VBA code is stored in the local global template rather than inside individual Word documents.

Consequently:

- Documents opened on the computer with the installed implementation can use the functionality.
- Opening the same documents on another computer will not provide the functionality unless the code and event handler are installed there as well.
- Sharing a `.docx` document does not transfer the VBA functionality.
- Reinstalling Microsoft Office or Windows may require reinstalling the VBA code and configuring the Quick Access Toolbar again.

To use the functionality on another computer, install both required VBA components in that computer's Normal.dotm template and configure its event initialization and Quick Access Toolbar button.

---

## Recommended Table Formatting Settings

For consistent picture placement and predictable resizing behavior, configure the Word table using the following settings.

### 1. Paragraph Alignment

- Select the paragraph inside the table cell.
- Set paragraph alignment to **Center**.

This ensures pictures are horizontally centered.

### 2. Table Properties → Options

- Open **Table Properties**.
- Click **Options**.
- Set all four cell margins to `0`:
  - Top: `0`
  - Bottom: `0`
  - Left: `0`
  - Right: `0`

### 3. Table Properties → Row

- Open **Table Properties**.
- Go to the **Row** tab.
- Enable **Specify height**.
- Set the desired row height.
- Change **Row height is** to **Exactly**.

This prevents the table row from expanding or changing its height when inserting or dragging and dropping pictures.

### 4. Table Properties → Cell

- Open **Table Properties**.
- Go to the **Cell** tab.
- Set Vertical alignment to **Center**.

This ensures pictures remain vertically centered inside their respective cells.

**Important:** Apply these formatting settings to the table before inserting pictures for consistent results.

---

## Development Note

AI-assisted development. The code was reviewed and tested by the author.

---

<p align="center">
  <a href="https://github.com/arrianmunsod">
    <strong>← BACK TO ARRIAN'S GITHUB PROFILE</strong>
  </a>
  <br>
  <sub>Explore more projects, scripts, and technical documentation.</sub>
</p>
