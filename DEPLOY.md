Deployment guide (GitHub -> Vercel)

1. Initialize a clean local repo (run from project root):

   git init
   git add .
   git commit -m "Initial commit - attendance preview app"
   git branch -M main

2. Create a GitHub repository (via GitHub website) and push:

   git remote add origin https://github.com/<your-username>/<repo-name>.git
   git push -u origin main

3. Import repo into Vercel:
   - Go to https://vercel.com/new and choose your GitHub repo.
   - Framework Preset: Other
   - Root Directory: leave blank (files at repo root)
   - Build & Output Settings: none (static)
   - Deploy

4. (Optional) For quick local deploy with Vercel CLI:
   - npm i -g vercel
   - vercel login
   - vercel --prod

Notes:
- The project is a static site (index.html, script.js, style.css).
- .vercelignore will prevent committing large binary files and venv directories.
- If you want a CI/CD workflow, link GitHub and Vercel: every push to main will redeploy.
