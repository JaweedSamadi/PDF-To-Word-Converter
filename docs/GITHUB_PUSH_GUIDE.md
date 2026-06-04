# GitHub Push Guide

Open a terminal in the folder that contains `PdfToWordConverter.sln`, then run:

```bash
git init
git add .
git commit -m "Initial PDF To Word Studio project"
git branch -M main
git remote add origin https://github.com/YOUR_USERNAME/YOUR_REPOSITORY.git
git push -u origin main
```

Replace `YOUR_USERNAME` and `YOUR_REPOSITORY` with your GitHub account and repository name.

Recommended repository name:

```text
PDF-To-Word-Studio
```

Before pushing, check what will be committed:

```bash
git status
```

Do not commit `bin`, `obj`, `.vs`, generated Word/PDF files, or archive files.
