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

### 
