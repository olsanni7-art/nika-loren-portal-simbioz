# GitHub Repository Summary: Nika Loren - Portal and Symbiosis

## Repository Information
- **Name:** nika-loren-portal-simbioz
- **Owner:** olsanni7-art
- **URL:** https://github.com/olsanni7-art/nika-loren-portal-simbioz
- **Access:** Private (protected by PAT)

## Authentication
- **Token:** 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
- **Type:** Personal Access Token (Classic)
- **Scopes:** repo (Full control of private repositories)
- **Usage:** Used for Git over HTTPS authentication
- **⚠️ SECURITY:** Keep this token secret! Do not share or commit to any repository.

## Project Structure
- `build_presentation.py` - Main script to generate PowerPoint presentation from Telegram export
- `render_pdf.py` - Script to render PPTX to PDF pages
- `Ника Лорен — Портал и Симбиоз.pptx` - Generated presentation (18 slides, 2 series)
- `Ника Лорен — Портал и Симбиоз.pdf` - PDF version of presentation
- `Ника Лорен — авторские тексты.md` - Author texts for all artworks
- `photos/` - 19 artwork photos from Telegram export
- `presentation_assets/` - 10 background images for slides
- `gallery_*.html` - Gallery web pages
- `index.html` - Main gallery index
- `Ника_Лорен_Галерея.zip` - Gallery zip archive
- `лорен канал/` - Original Telegram export directory

## Generated Content
- **Slides:** 18 total
  - Title slide
  - Overview slide
  - 5 works from first series
  - 8 works from second series
  - Final slide with thanks
- **Works covered:**
  - 5 works from the "Portal" series
  - 8 works from the "Symbiosis" series

## Git Commands
```bash
# Check status
git status

# Pull updates
git pull origin main

# Add and commit
git add .
git commit -m "description"
git push origin main
```

## Token Renewal
If token expires or needs regeneration:
1. Go to: https://github.com/settings/tokens
2. Generate new token with `repo` scope
3. Update remote URL:
   ```bash
   git remote set-url origin https://NEW_TOKEN@github.com/olsanni7-art/nika-loren-portal-simbioz.git
   git push -u origin main
   ```

## Last Updated
- Repository created: December 11, 2026
- Git init + first commit: Done
- GitHub push: Successful
- Token generated: Successfully authenticated