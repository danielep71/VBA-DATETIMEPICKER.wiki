# 📘 Wiki Upload Guide

<p align="left">
  <img alt="Purpose" src="https://img.shields.io/badge/purpose-publish_wiki_pages-217346">
  <img alt="Target" src="https://img.shields.io/badge/target-GitHub_Wiki-blue">
  <img alt="Files" src="https://img.shields.io/badge/files-markdown-lightgrey">
</p>

This folder contains a complete GitHub Wiki page set for `VBA-DATETIMEPICKER`.

---

## 🧭 Option 1 — Copy through the GitHub Wiki UI

<p align="left">
  <img alt="Method" src="https://img.shields.io/badge/method-browser_UI-blue">
  <img alt="Difficulty" src="https://img.shields.io/badge/difficulty-easy-brightgreen">
</p>

1. Open the repository on GitHub.
2. Go to the **Wiki** tab.
3. Create each page using the corresponding file name without `.md`.
4. Paste the content of each Markdown file.
5. Save the page.
6. Create `_Sidebar` and `_Footer` using `_Sidebar.md` and `_Footer.md`.

This method is simple, but slower for many pages.

---

## 🧰 Option 2 — Clone the GitHub Wiki repository

<p align="left">
  <img alt="Method" src="https://img.shields.io/badge/method-git_clone-6f42c1">
  <img alt="Difficulty" src="https://img.shields.io/badge/difficulty-recommended-217346">
</p>

GitHub Wikis are Git repositories. You can clone the wiki repository, copy these files, commit, and push.

```bash
git clone https://github.com/danielep71/VBA-DATETIMEPICKER.wiki.git
cd VBA-DATETIMEPICKER.wiki

# copy the generated .md files into this folder

git add .
git commit -m "docs(wiki): add detailed DatePicker wiki pages"
git push
```

---

## 🏷️ Page names

<p align="left">
  <img alt="Naming" src="https://img.shields.io/badge/naming-GitHub_wiki_slugs-orange">
  <img alt="Sidebar" src="https://img.shields.io/badge/sidebar-included-blue">
</p>

The filenames are already chosen to produce readable GitHub Wiki page slugs:

```text
Getting-Started.md
Installation-and-Import.md
Workbook-Lifecycle.md
Public-API.md
Settings-and-Configuration.md
Architecture.md
```

GitHub will display them as pages such as **Getting Started**, **Installation and Import**, and **Workbook Lifecycle**.

---

## ✅ After publishing

<p align="left">
  <img alt="Validation" src="https://img.shields.io/badge/validation-recommended-brightgreen">
  <img alt="Links" src="https://img.shields.io/badge/links-check_sidebar-blue">
</p>

After upload, check:

- 🏠 `Home` loads correctly
- 🧭 `_Sidebar` links resolve
- 🧾 `_Footer` appears on pages
- 🖼️ images referenced in the README still point to valid repository assets
- 🔗 code links or repository links are correct
- 🧪 examples match the current VBA module names and public APIs
