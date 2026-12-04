#!/usr/bin/env Rscript
suppressPackageStartupMessages(library(plumber))
port <- as.integer(Sys.getenv("PORT", "5602"))

router <- pr("api.R")
if (dir.exists("web/dist")) router <- pr_static(router, "/", "web/dist")
router$run(host = Sys.getenv("HOST", "0.0.0.0"), port = port)
