# GitHub Upload Steps

The local launch kit is already a Git repository and already has a commit.

Remote repository requested:

`git@github.com:shahriar0247/power-tv.git`

## Recommended Commands

Run these from the Power TV folder:

```powershell
git status
git branch -M main
git remote add origin git@github.com:shahriar0247/power-tv.git
git push -u origin main
```

If `origin` already exists, use:

```powershell
git remote set-url origin git@github.com:shahriar0247/power-tv.git
git push -u origin main
```

## Important

Do not re-run the starter command `echo "# power-tv" >> README.md` now. The README already contains the launch-kit overview.

The current QR code still points to a placeholder:

`https://shahriar0247.github.io/power-tv/`

After the real GitHub Pages, YouTube, Facebook, or Linktree URL is ready, update the QR target and regenerate:

```powershell
python scripts/generate_launch_assets.py
```

Then rebuild the presentation so the QR inside the deck uses the final link.

