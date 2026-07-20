#!/bin/bash
# Script to push Hedgepoint Business Case to GitHub repository
# Usage: ./push_to_github.sh YOUR_GITHUB_TOKEN

set -e  # Exit on error

echo "🚀 Pushing Hedgepoint Business Case to GitHub repository: matteolucato00-jpg/He"

# Check if token is provided
if [ $# -eq 0 ]; then
    echo "❌ Error: Please provide your GitHub Personal Access Token"
    echo "Usage: ./push_to_github.sh YOUR_GITHUB_TOKEN"
    echo ""
    echo "How to get a token:"
    echo "1. Go to GitHub → Settings → Developer settings → Personal access tokens → Tokens (classic)"
    echo "2. Generate new token with 'repo' scope"
    echo "3. Copy the token and use it with this script"
    exit 1
fi

GITHUB_TOKEN="$1"

# Set up remote with token authentication
echo "🔐 Setting up authenticated remote..."
git remote set-url origin "https://${GITHUB_TOKEN}@github.com/matteolucato00-jpg/He.git"

# Push to main branch
echo "📤 Pushing to main branch..."
git push origin main

echo ""
echo "✅ Successfully pushed to GitHub!"
echo "📁 Repository: https://github.com/matteolucato00-jpg/He"
echo "📊 Presentation: https://github.com/matteolucato00-jpg/He/blob/main/Strategic_Hedging_Arabica_Coffee_Producer_Hedgepoint.pptx"
echo "📚 README: https://github.com/matteolucato00-jpg/He/blob/main/README.md"

# Reset remote to original (for security)
echo ""
echo "🔒 Resetting remote URL for security..."
git remote set-url origin "https://github.com/matteolucato00-jpg/He.git"
echo "✅ Done! Your token is no longer stored in the git config."