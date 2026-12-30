# Right Now DocSmith

A document generator and organizing hub for **Kubuntu** designed for seamless USB syncing with **LibreOffice on Ubuntu Touch** using **Right Now Lasso**.

## Features
- Create and organize `.odt`, `.ods`, `.odp`, `.docx`, `.xlsx`, `.pptx`, `.pdf`, `.txt`, and `.md` files.
- Scrollable card view with auto-generated thumbnails (via LibreOffice & `pdftoppm`).
- Tagging sidebar, search bar, and custom card colors saved in `~/.local/share/RightNowDocSmith/metadata.json`.
- Real-time folder watching for two-way edits synced back from Ubuntu Touch.
- Opens files directly in your Kubuntu system default app (`xdg-open`).

## Install from `.deb`
Download the latest `.deb` from the **Releases** page, then run:

```bash
sudo apt install ./right-now-docsmith_1.0.0_all.deb
```

## Sync Folder for Ubuntu Touch (Right Now Lasso)
Point **Right Now Lasso** to sync this folder with your Ubuntu Touch phone:
`~/.local/share/RightNowDocSmith/documents`

## Acknowledgments
Built with coding assistance from Google Gemini.
