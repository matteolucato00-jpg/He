# How to Push to GitHub

## Your Repository
**Name:** He  
**Owner:** matteolucato00-jpg  
**URL:** https://github.com/matteolucato00-jpg/He

## Files Ready to Push
All presentation files are staged and ready in the local repository:
- ✅ `Strategic_Hedging_Arabica_Coffee_Producer_Hedgepoint.pptx` (main presentation)
- ✅ `README.md` (documentation)
- ✅ `assets/` (all charts)
- ✅ Python scripts (`build_deck.py`, `make_charts.py`, etc.)
- ✅ `push_to_github.sh` (push script)

## Steps to Push

### Option 1: Using the Push Script (Recommended)
1. Generate a GitHub Personal Access Token:
   - Go to GitHub → Settings → Developer settings → Personal access tokens → Tokens (classic)
   - Generate new token with **`repo`** scope
   - Copy the token

2. Run the push script:
   ```bash
   cd /projects/sandbox/Hedge
   ./push_to_github.sh YOUR_TOKEN_HERE
   ```

### Option 2: Manual Push
```bash
cd /projects/sandbox/Hedge

# Set up authentication
git remote set-url origin https://YOUR_TOKEN@github.com/matteolucato00-jpg/He.git

# Push to GitHub
git push origin main

# Reset for security
git remote set-url origin https://github.com/matteolucato00-jpg/He.git
```

### Option 3: Using GitHub CLI
```bash
cd /projects/sandbox/Hedge
gh auth login  # Follow prompts
git push origin main
```

## What's Included

### 🎯 Main Presentation
- **15 slides** following Hedgepoint design system
- **Updated with:** Candidate: Matteo Lucato, Date: 19 July 2026
- **Complete payoff analysis** with charts
- **Professional business case** structure

### 🛠️ Supporting Files
- **`build_deck.py`** - Regenerates the presentation with updated info
- **`make_charts.py`** - Generates all payoff and scenario charts
- **`assets/`** - 6 chart images (PNG format)
- **`README.md`** - Complete documentation

## Quick Verification
To verify everything is ready:
```bash
cd /projects/sandbox/Hedge
git status  # Should show "nothing to commit, working tree clean"
ls -la *.pptx  # Should show both PowerPoint files
```

## After Pushing
- Your presentation will be at: `https://github.com/matteolucato00-jpg/He/blob/main/Strategic_Hedging_Arabica_Coffee_Producer_Hedgepoint.pptx`
- The README will be at: `https://github.com/matteolucato00-jpg/He`
- All charts and scripts will be available in the repository

---

**Need help?** If you have issues pushing, you can:
1. Try using SSH instead of HTTPS
2. Check if the repository exists and you have write permissions
3. Make sure your token has the correct `repo` scope