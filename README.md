# Wormhole

Wormhole is a Windows desktop file converter for documents, presentations,
spreadsheets, images, archives, 3D models, and audio/video.

## Features

- Convert supported files through a simple desktop interface.
- Add conversion commands to File Explorer's context menu.
- Choose a minimal installation that keeps the Explorer menu but omits the
  Start Menu shortcut.

## Install

Download the latest [Wormhole installer](https://sourceforge.net/projects/wormhole-file-converter/files/latest/download)
and follow the setup prompts. The installer can install required conversion
tools and register Wormhole in File Explorer.

## Build from source

1. Clone the repository:

   ```powershell
   git clone https://github.com/DirectedHunt42/Wormhole.git
   ```

2. Install Python and the packages listed in `Requirements.txt`.
3. Install Inno Setup 6 or 7.
4. Run `Build.bat`. It builds `wormhole.exe`, stages only the files needed by
   the installer, creates `Downloads/Wormhole_setup.exe`, and removes its
   temporary staging directory.

To build only the application executable, run `Compile.bat`.
