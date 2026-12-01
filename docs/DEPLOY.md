# Deploy the Formatly API on Render

This guide deploys the API as a Docker web service on Render's free plan. The front end will be hosted separately later.

## 1. Put the project on GitHub

Create a GitHub repository. If you are making a new one, leave it empty: do not add a README, license, or `.gitignore` on GitHub. From the project folder in PowerShell, run:

```powershell
git remote add origin https://github.com/Abdulrahman-dotcom/formatly.git
git push -u origin master
```

If `origin` is already set, update it with `git remote set-url origin https://github.com/Abdulrahman-dotcom/formatly.git`, then push with `git push -u origin master`.

The repository ignores `.env`, `storage/`, and `samples/`. Keep them ignored: `.env` can contain private settings, storage contains uploaded documents and generated files, and samples are test documents. Do not force-add them.

## 2. Create the Render service

Create a Render account and connect GitHub. Render's current first-deploy guide says its free resources do not require payment information, but check the sign-up page because account requirements can change. [Render's first-deploy guide](https://render.com/docs/your-first-deploy)

In Render, choose **New → Blueprint**, select this repository, and confirm the `render.yaml` settings. The Blueprint creates one Docker web service on the free plan, uses `/api/health`, and deploys on commits to the linked branch. It selects Frankfurt, Render's nearest listed region to West Africa; the other listed choices are in the United States or Singapore. [Render regions](https://render.com/docs/regions)

If creating the service manually instead, use:

- **Type:** Web Service; **Runtime:** Docker; **Plan:** Free
- **Region:** Frankfurt
- **Dockerfile:** `./Dockerfile`
- **Health check path:** `/api/health`
- **Auto-deploy:** On commit
- **Environment:** `MAX_CONCURRENT_JOBS=1`, `MAX_UPLOAD_MB=10`, `JOB_RETENTION_HOURS=24`, and `SOFFICE_PATH=/usr/bin/soffice`
- Add `ALLOWED_ORIGINS` yourself in the dashboard. Do not include a trailing slash in an origin.

The code reads the retention setting as `JOB_RETENTION_HOURS`; that is the name used by this project.

## 3. Set the front-end origin

When the front end is hosted on Netlify or Vercel, copy its full site origin from the browser address bar. Set `ALLOWED_ORIGINS` in the Render service's **Environment** settings, for example:

```text
https://your-formatly-site.netlify.app
```

For more than one site, separate origins with commas, such as `https://site-one.netlify.app,https://site-two.vercel.app`. Use `*` only if you intentionally want to allow every origin. An empty value allows same-origin use only. You can change this value later in the Render dashboard without editing or pushing code; saving an environment change may restart/redeploy the service.

## 4. Check the service and logs

After the first deploy says **Live**, open the service's **Logs** tab to read startup and request logs. PDF conversion logs include server memory measurements before and after conversion; they are for server diagnostics and are not included in API responses.

Open `https://your-service-name.onrender.com/api/health` in a browser. It reports `pdf_available`, `uptime_seconds`, `started_at`, `memory_mb` (current resident memory), and `memory_hwm_mb` (the process's peak resident memory where Linux provides `/proc`). Memory values are `null` on systems where those readings are unavailable.

From PowerShell in the project folder, run the live smoke test with a local `.docx` file:

```powershell
.venv\Scripts\python.exe scripts\smoke_test.py https://your-service-name.onrender.com "samples\messy\sample-b-fake-headings-bold-only.docx" --outputs both
```

The script checks health, templates, upload and processing, then saves returned files under `smoke-output\`. Exit code `0` means both outputs passed; exit code `2` means Word succeeded and PDF export failed; any other nonzero result means the smoke check itself failed. Install project dependencies first with `pip install -r requirements.txt` if `httpx` is missing.

## 5. Free-plan limits

Render's current free web services sleep after 15 minutes without traffic and typically take about a minute to wake. Their local filesystem is temporary: files disappear on spin-down, restart, or redeploy, and Render may restart a free service at any time. The service therefore deletes old jobs at startup and keeps generated files only for the configured retention period while it is running. Do not use this disk for long-term storage. [Render free service limits](https://render.com/docs/free)

The free web service currently has 512 MB RAM. PDF conversion runs one job at a time by default; check the service logs and `/api/health` memory readings if a conversion fails. If a log says the server ran out of memory making the PDF, first lower `MAX_UPLOAD_MB` and keep `MAX_CONCURRENT_JOBS=1`. If that is still not enough, a paid Starter instance is a later option; this setup does not require one.

## 6. Optional: try Docker locally

This step is optional. Install and start Docker Desktop, then use PowerShell in the project folder:

```powershell
docker build -t formatly .
docker run --rm -p 8000:8000 formatly
```

Open `http://localhost:8000/api/health`. Stop the container with `Ctrl+C`. Docker is not required to run the Python smoke test against the deployed service.
