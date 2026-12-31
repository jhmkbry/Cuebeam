# Cuebeam

<p align="center">
  <img src="assets/cuebeam-logo.png" alt="Cuebeam logo" width="180">
</p>

Cuebeam is a visual event controller for displaying images, videos, PDFs, and PowerPoint presentations during live events.

It provides a simple operator interface for managing a queue while sending the selected visual to a clean Stage window that can be moved to a second monitor, TV, projector, or LED wall.

## Why I built Cuebeam

I was tasked with managing visuals for company events, but I could not find a reliable and straightforward tool that fit the way our events worked. Instead of settling for something that was difficult to operate, I built Cuebeam for myself.

It started as a practical event-day solution and grew into a dedicated visual control tool focused on clarity, speed, and dependable live presentation.

## Features

- Queue images, videos, PDFs, and PowerPoint files.
- Expand PDFs into individual pages in the queue.
- Expand PowerPoint presentations into individual slides.
- Display the selected visual in a clean Stage window.
- Automatically open the Stage on a second monitor when running the desktop app.
- Fullscreen Stage output for TVs, projectors, and LED walls.
- Previous and next navigation with keyboard arrow support.
- Previous and next previews with thumbnails.
- Video playback controls with autoplay and pause/play synchronization.
- Single-item and all-items loop modes.
- Video mute and volume controls.
- Audio output selection.
- Queue reordering with up and down controls.
- Live controller preview that mirrors the Stage output.
- Drag-and-drop media importing.
- Cue notes for event operators.
- Cuebeam branding and custom favicon.

## Running the web version

Requirements:

- Node.js
- npm

Install the dependencies:

```bash
npm install
```

Start the web app with any static file server. For example:

```bash
npx serve .
```

Then open the local URL shown by the server.

The web version can open the Stage in a new window. Browser security restrictions may prevent it from automatically selecting a specific monitor, so move the Stage window to the desired display manually if needed.

## Building the Windows app

Cuebeam can also be packaged as a Windows installer using Electron.

```bash
python build_exe.py
```

The installer will be created in:

```text
release/Cuebeam-1.0.0-x64.exe
```

You can also run the app directly during development:

```bash
npm start
```

When running as the desktop app, Cuebeam detects a connected second monitor and opens the Stage there in fullscreen by default.

## Supported media

- Images: common browser-supported image formats
- Video: common browser-supported video formats
- PDF: rendered page by page
- PowerPoint: `.pptx`, rendered slide by slide

## Event-day workflow

1. Open Cuebeam.
2. Add the event visuals to the queue.
3. Confirm the order and reorder items as needed.
4. Open the Stage window.
5. Move or allow the Stage to open on the output monitor.
6. Select visuals from the queue as the event progresses.

## Project status

Cuebeam is an actively developed personal event tool. It is built around the needs of live company events and may continue to evolve as new production requirements come up.

## Author

Created by **John Mark Boragay**

- Website: [jhmkbry.vercel.app](https://jhmkbry.vercel.app/)
- GitHub/social handle: [@jhmkbry](https://jhmkbry.vercel.app/)

## License

This project is currently shared for personal and educational use. Add a formal license here if you decide how you want others to use, modify, and distribute Cuebeam.
