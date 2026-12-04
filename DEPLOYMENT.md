# Deployment

The production build is one container: Plumber serves both the API and the
compiled React page. Johanna opens one URL and does not need R, Node, or admin
access on her computer.

## Recommended location

Deploy behind the lab or UCLA's existing authenticated web gateway. Do not make
the service anonymously public: generated workbooks include recharge IDs,
billing amounts, and fund-manager contact information.

For a private DATASETS LOG, the hosting owner needs to provide:

- `GOOGLE_SERVICE_ACCOUNT_JSON`: Google service-account JSON; share the private
  DATASETS LOG with that service account email as Viewer.

Johanna's official Excel templates are included as built-in defaults. A user can
run a monthly report without selecting templates. Selecting a replacement in
the website saves it under `/data/templates` and overrides the corresponding
built-in default. Mount persistent EasyPanel storage at `/data/templates` so
uploaded replacements survive container rebuilds.

## Build and health check

```sh
docker build -t metabolomics-recharges .
docker run --rm -p 5602:5602 --env-file deployment.env metabolomics-recharges
curl http://127.0.0.1:5602/api/health
```

Open `http://127.0.0.1:5602/` for a local container test. In production, the
platform must terminate HTTPS and require UCLA/lab authentication.

## EasyPanel setup

Create **one App service**. Do not create separate React and R services: the
Docker image builds React and Plumber serves both the compiled website and API.

Use these settings:

1. **Source:** GitHub, repository `graeberlab-ucla/metabolomics-center-operations`,
   branch `sophia/land-recharges-script` (until this work is merged).
2. **Build path:** `/`.
3. **Builder:** `Dockerfile`, with Dockerfile path `Dockerfile`. Do not select
   Nixpacks, Buildpacks, or Railpack.
4. **Environment:** set `PORT=5602` and `HOST=0.0.0.0`.
5. **Domain:** add the desired HTTPS domain and set its internal target port to
   `5602`. Do not publish a separate API port; the website calls `/api` on the
   same domain.
6. **Deploy:** use **Force Rebuild** for the first corrected deployment so an
   older cached image without `plumber` cannot be reused.

Do not add a `docker-compose.yml` at the repository root when deploying as an
App service. EasyPanel checks the repository out as the build path and writes
its own `docker-compose.yml` (one service, named `app`) there; a repository file
with that name replaces it, EasyPanel's override then only adds labels and the
environment to a service that no longer has an image or a build section, and the
deploy stops with:

```text
service "app" has neither an image nor a build context specified: invalid compose project
```

The Docker build now verifies that every required R package, including
`plumber`, was installed. A missing package therefore fails the build instead
of producing a container that crashes only after deployment. The container
also reports health through `/api/health`.

### Compose service instead of an App service

The repository also ships `docker-compose.easypanel.yml` for a **Compose**
service. To use it, create **one Compose service**:

1. **Source:** Git, repository and branch as above.
2. **Build path:** `/`.
3. **Docker Compose File:** `docker-compose.easypanel.yml` (the name keeps it
   from colliding with EasyPanel's own `docker-compose.yml`).
4. **Environment:** the optional values from `.env.example`; leave them blank
   unless the DATASETS LOG is private. Compose interpolates `.env` values, so a
   literal `$` must be written as `$$`.
5. **Domain:** internal service `web`, target port `5602`, protocol HTTP.
6. **Storage:** the compose file mounts the `templates` volume at
   `/data/templates`; no separate volume setting is needed.

Deploying that file through an **App** service does not work: an App service
always uses its own generated compose file.

### Private Excel templates

The website starts with Johanna's recharge and S&S templates. Johanna
can click either template control to upload a replacement. The uploaded file
is reused until another replacement is selected. Add a persistent EasyPanel
volume mounted at `/data/templates`; otherwise an uploaded replacement
disappears when the container is recreated and the website returns to the
built-in default. Yearly reports do not require either template.

### Google Sheet access

If the DATASETS LOG remains readable without authentication, no Google secret
is needed. If it is private, set `GOOGLE_SERVICE_ACCOUNT_JSON` and share the
sheet with the service account's email as Viewer. Never commit that JSON or put
it in a Docker build argument.

### Expected startup log

The deployed service should contain this line:

```text
Running plumber API at http://0.0.0.0:5602
```

If the logs instead show `there is no package called 'plumber'`, EasyPanel is
running an old image or did not use this Dockerfile. Recheck the branch, build
path, and builder, then choose **Force Rebuild**.

## Decision needed from the lab

Ask Eddy or Tom which existing private host/gateway should run the container and
who can create the Google service account. If no private host is available, the
fallback is Eddy's portable local package, but that requires a Windows packaging
and update workflow and is less convenient than a single managed URL.

## Saved templates

The official monthly recharge and S&S Bulk Import templates are built into
the image as defaults. Uploaded replacements are saved in `/data/templates`
(`TEMPLATE_DIR`) and take precedence. In EasyPanel, add a **volume mount** at
`/data/templates` so replacements survive redeploys. Without it, the website
returns to the built-in defaults when the container is recreated.

