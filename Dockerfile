FROM node:22-bookworm-slim AS web-build
RUN corepack enable
WORKDIR /build/web
COPY web/package.json web/pnpm-lock.yaml ./
RUN pnpm install --frozen-lockfile
COPY web/ ./
RUN pnpm build

FROM rocker/r-ver:4.5.1
RUN apt-get update && apt-get install -y --no-install-recommends \
    ca-certificates curl libcurl4-openssl-dev libssl-dev libxml2-dev \
    libsodium-dev libuv1-dev zlib1g-dev && \
    rm -rf /var/lib/apt/lists/*
RUN R -q -e "install.packages(c('plumber','jsonlite','readr','dplyr','openxlsx','googlesheets4'), repos='https://cloud.r-project.org')" && \
    Rscript -e "pkgs <- c('plumber','jsonlite','readr','dplyr','openxlsx','googlesheets4'); stopifnot(all(vapply(pkgs, requireNamespace, logical(1), quietly=TRUE)))"
WORKDIR /app
COPY api.R run_api.R met_ctr_monthly_yearly_reports.R ./
COPY default_templates/ ./default_templates/
COPY --from=web-build /build/web/dist ./web/dist
RUN mkdir -p /data/templates
ENV PORT=5602 HOST=0.0.0.0 TEMPLATE_DIR=/data/templates DEFAULT_TEMPLATE_DIR=/app/default_templates
VOLUME /data/templates
EXPOSE 5602
HEALTHCHECK --interval=30s --timeout=5s --start-period=20s --retries=3 \
  CMD curl --fail --silent http://127.0.0.1:5602/api/health >/dev/null || exit 1
CMD ["Rscript", "run_api.R"]
