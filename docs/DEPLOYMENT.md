# Production deployment

1. Check git status and compare origin/main. Use the project virtualenv and targeted unittest cases under tests. Run in an isolated copy to avoid touching local data. Verify changed JS with node --check.
2. Push only the approved changes to main. The existing GitHub push webhook calls /api/github-deploy on nkw.pythonanywhere.com. The server checks the signature and fast-forwards origin main before reloading WSGI.
3. Verify the latest GitHub delivery for the pushed SHA. Expect HTTP 200. Verify the login gate and an authenticated changed page. A login response alone cannot confirm the revision.
4. The unsigned webhook and missing server secret were fixed in December 2026. The app checks GITHUB_WEBHOOK_SECRET first and then ~/.ae-deploy-secret. Keep this and ~/.nkw-slides.json private (mode 600). Never log values.
5. For failures check the delivery status and PythonAnywhere error log. Manual fallback in PythonAnywhere Bash is cd ~/ae_performance_tracker && git pull --ff-only origin main && git rev-parse --short HEAD followed by Web → Reload. Stop on divergence and preserve local work.
6. Never replace performance_tracker.db, instance/slide-publish.db or published Drive files during deployment. Back up the affected database before schema or destructive changes.
