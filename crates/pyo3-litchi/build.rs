fn main() {
    // On macOS the importing interpreter resolves the extension's Python symbols.
    pyo3_build_config::add_extension_module_link_args();
}
