# fastexcel (development version)

* New `write_excel()` writes a data frame, an Arrow `Table` or `RecordBatch`, or
  a named list of them (one worksheet each) to an `.xlsx` workbook with the Rust
  `rust_xlsxwriter` crate. It returns the workbook as a raw vector, so callers
  can upload it to cloud storage without a temporary file, and with `path` it
  also writes a file. Each worksheet gets a bold, frozen header row and fitted
  column widths. Errors while writing cells have the new class
  `fastexcel_write_error`.
* Installing on Windows now works with a Rust toolchain whose default target is
  MSVC, as on GitHub's Windows runners. The build now compiles for
  `x86_64-pc-windows-gnu`, which Rtools can link, and adds that target with
  `rustup` when it is missing. Before, the link step failed with
  `undefined reference to __chkstk`.
* Building from source now needs rustc 1.89 or newer, the minimum version of the
  `zip` 9 crate that `rust_xlsxwriter` uses. The vendored crates in
  `src/rust/vendor.tar.xz` grow from 4.4 MB to 7.6 MB.
* The package now ships its Rust crate dependencies in `src/rust/vendor.tar.xz`
  and builds them offline with `cargo build --offline`. Installing from source
  no longer downloads crates from crates.io, so the package builds in network
  sandboxes such as Nix and meets CRAN's policy for Rust packages. Building from
  source now also needs `xz` to extract the vendored crates.
* fastexcel now requires R 4.2 or newer. The build script uses the `_`
  placeholder of the native pipe, which R 4.2 added.

# fastexcel 0.1.0

* Initial release of `fastexcel`, an R package for reading Excel workbooks with a Rust-backed parser.
* Added workbook reading powered by the Rust `fastexcel` crate, providing a fast native implementation for importing Excel data into R.
* Added Arrow-first results so workbook data can move efficiently into Arrow-based workflows and downstream R analysis.
* Added R package integration around the Rust reader, including package documentation, tests, and examples for the initial API.
* Added support for building the native Rust component as part of the R package installation process.
* This release establishes the initial package API and project structure for future improvements to Excel import coverage, performance, and ergonomics.
