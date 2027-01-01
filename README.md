# Business Plan Builder

Static browser-only business plan builder.

## Host on GitHub Pages

1. Create a new GitHub repository.
2. Upload the files in this folder (`index.html`, `site.js`, `docx.iife.js`, `README.md`) to the repository root.
3. In the repository settings, open **Pages**.
4. Under **Build and deployment**, choose **Deploy from a branch**.
5. Choose branch `main` and folder `/ (root)`, then save.
6. GitHub will publish the site at `https://<username>.github.io/<repository>/`.

`index.html` is self-contained and includes the Word export library. `site.js` is the application code and `docx.iife.js` is the bundled document library.
