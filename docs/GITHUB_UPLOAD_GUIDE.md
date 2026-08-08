# GitHub upload guide

## Upload through GitHub website

1. Create a new repository on GitHub.
2. Unzip `Phadora-A-v1.35-GitHub-ready.zip`.
3. Open the extracted `Phadora-A-v1.35-GitHub/` folder.
4. Upload all files and folders inside it to the repository.
5. Commit the upload.

## Upload with Git command line

Run these commands inside the extracted `Phadora-A-v1.35-GitHub/` folder:

```bash
git init
git add .
git commit -m "Initial release of Phadora-A v1.35"
git branch -M main
git remote add origin https://github.com/<your-name>/<your-repo>.git
git push -u origin main
```

## Recommended repository settings

- Do not upload `dist/`, `build/`, `.venv/`, or `.phadora_a_build_venv/`.
- Keep raw experimental datasets outside the repository unless you intentionally publish them.
- Add an open-source license only after deciding how the software should be distributed and reused.
