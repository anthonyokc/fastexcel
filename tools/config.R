# Note: Any variables prefixed with `.` are used for text
# replacement in the Makevars.in and Makevars.win.in

# check the packages MSRV first
source("tools/msrv.R")

# check DEBUG and NOT_CRAN environment variables
env_debug <- Sys.getenv("DEBUG")
env_not_cran <- Sys.getenv("NOT_CRAN")

# check if the vendored zip file exists
vendor_exists <- file.exists("src/rust/vendor.tar.xz")

is_not_cran <- env_not_cran != ""
is_debug <- env_debug != ""

if (is_debug) {
  # if we have DEBUG then we set not cran to true
  # CRAN is always release build
  is_not_cran <- TRUE
  message("Creating DEBUG build.")
}

if (!is_not_cran) {
  message("Building for CRAN.")
}

# CRAN allows at most 2 build jobs, so limit cargo to 2 jobs for CRAN builds.
# When the vendored crates are present, cargo always builds offline from them,
# so a build needs no network access (CRAN policy, Nix sandbox).
.cran_flags <- paste(
  ifelse(!is_not_cran, "-j 2", ""),
  ifelse(vendor_exists, "--offline", "")
) |>
  trimws()

# when DEBUG env var is present we use `--debug` build
.profile <- ifelse(is_debug, "", "--release")
.clean_targets <- ifelse(is_debug, "", "$(TARGET_DIR)")

# We specify this target when building for webR
webr_target <- "wasm32-unknown-emscripten"

# here we check if the platform we are building for is webr
is_wasm <- identical(R.version$platform, webr_target)

# print to terminal to inform we are building for webr
if (is_wasm) {
  message("Building for WebR")
}

is_windows <- .Platform[["OS.type"]] == "windows"

# R on Windows links with the MinGW-w64 toolchain of Rtools, so cargo must build
# for the Windows GNU target. Without `--target`, cargo builds for the host
# target of the toolchain, which rustup sets to the MSVC target by default. Rtools
# cannot link an MSVC library (undefined `__chkstk` and `??_7type_info@@6B@`).
windows_target <- function() {
  if (identical(R.version$arch, "aarch64")) {
    "aarch64-pc-windows-gnullvm"
  } else {
    "x86_64-pc-windows-gnu"
  }
}

# The standard library of a target is installed when
# `rustc --print target-libdir` names a folder that exists.
rust_target_installed <- function(target) {
  libdir <- tryCatch(
    suppressWarnings(system2(
      "rustc",
      c("--print", "target-libdir", "--target", target),
      stdout = TRUE,
      stderr = FALSE
    )),
    error = function(e) character()
  )
  length(libdir) == 1L && dir.exists(libdir)
}

# If the target is missing and rustup is available, install the target. CRAN's
# Windows machines already have the GNU target, so this never runs there.
ensure_rust_target <- function(target) {
  if (rust_target_installed(target)) {
    return(invisible(target))
  }
  if (nzchar(Sys.which("rustup"))) {
    message("Installing the Rust target `", target, "` with rustup.")
    system2("rustup", c("target", "add", target))
  }
  if (!rust_target_installed(target)) {
    stop(
      "\n------------------ [RUST TARGET NOT INSTALLED]------------------\n",
      "- R on Windows needs the Rust target `", target, "`.\n",
      "- Install it with: rustup target add ", target, "\n",
      "----------------------------------------------------------------"
    )
  }
  invisible(target)
}

# the cargo target, or NULL for the host target
cargo_target <- if (is_wasm) {
  webr_target
} else if (is_windows) {
  ensure_rust_target(windows_target())
} else {
  NULL
}

# we check if we are making a debug build or not
# if so, the LIBDIR environment variable becomes:
# LIBDIR = $(TARGET_DIR)/{target}/debug
# this will be used to fill out the LIBDIR env var for Makevars.in
cfg <- if (is_debug) "debug" else "release"

# used to replace @LIBDIR@
.libdir <- paste(c(cargo_target, cfg), collapse = "/")

# use this to replace @TARGET@
# we specify the target on webR and on Windows
.target <- if (is.null(cargo_target)) "" else paste0("--target=", cargo_target)

# add panic exports only for WASM builds
.panic_exports <- ifelse(
  is_wasm,
  "CARGO_PROFILE_DEV_PANIC=\"abort\" CARGO_PROFILE_RELEASE_PANIC=\"abort\" ",
  ""
)

# if windows we replace in the Makevars.win.in
mv_fp <- ifelse(
  is_windows,
  "src/Makevars.win.in",
  "src/Makevars.in"
)

# set the output file
mv_ofp <- ifelse(
  is_windows,
  "src/Makevars.win",
  "src/Makevars"
)

# delete the existing Makevars{.win/.wasm}
if (file.exists(mv_ofp)) {
  message("Cleaning previous `", mv_ofp, "`.")
  invisible(file.remove(mv_ofp))
}

# read as a single string
mv_txt <- readLines(mv_fp)

# replace placeholder values
new_txt <- gsub("@CRAN_FLAGS@", .cran_flags, mv_txt) |>
  gsub("@PROFILE@", .profile, x = _) |>
  gsub("@CLEAN_TARGET@", .clean_targets, x = _) |>
  gsub("@LIBDIR@", .libdir, x = _) |>
  gsub("@TARGET@", .target, x = _) |>
  gsub("@PANIC_EXPORTS@", .panic_exports, x = _)

message("Writing `", mv_ofp, "`.")
con <- file(mv_ofp, open = "wb")
writeLines(new_txt, con, sep = "\n")
close(con)

message("`tools/config.R` has finished.")
