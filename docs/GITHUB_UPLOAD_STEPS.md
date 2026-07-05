# GitHub Upload Steps

This folder is already prepared as a Git repository.

If a GitHub repository already exists, add it as the remote:

```powershell
git remote add origin https://github.com/YOUR_USERNAME/power-tv-launch.git
git branch -M main
git push -u origin main
```

If the repository does not exist yet:

1. Create a new GitHub repository named `power-tv-launch`.
2. Do not initialize it with a README, because this project already has one.
3. Copy the repository URL.
4. Run the commands above with the real URL.

For GitHub Pages:

1. Open the repository settings.
2. Go to Pages.
3. Deploy from the `main` branch.
4. Set the folder to `/site` if available. If GitHub only allows root or `/docs`, move `site/index.html` to `docs/index.html` or use a GitHub Pages action.

Current QR target:

```text
https://powertvnews.github.io/launch
```

If the final GitHub Pages URL is different, update `SUBSCRIBE_URL` in `scripts/generate_launch_assets.py`, run the asset generator again, and reprint the QR assets.
