//! The command-line grammar.
//!
//! Verbs, argument order and option names follow OfficeCLI
//! (OfficeCLI `src/officecli/CommandBuilder*.cs`): the file comes
//! first, then the path, then options. Litchi-specific spellings are noted on
//! each option.

use std::path::PathBuf;

use clap::{Args, CommandFactory, FromArgMatches, Parser, Subcommand, ValueEnum};

/// Open, read, query and edit Office documents through Litchi's unified
/// operations layer.
///
/// Writes save in place atomically unless `--out` names another file. Exit
/// statuses: 0 success, 1 other failure, 2 usage, 3 path, 4 property or
/// argument, 5 unsupported, 6 I/O, 7 corrupt input, 8 protected, 9 a
/// best-effort batch with failed items or a `--unsupported warn` write that
/// skipped properties.
#[derive(Debug, Parser)]
#[command(name = "litchi", version, about, long_about = None)]
pub(crate) struct Cli {
    /// Print JSON: the node view for reads, the batch result for writes.
    #[arg(long, global = true)]
    json: bool,
    /// Unlock the input with a password read from this environment variable.
    #[arg(long, global = true, value_name = "NAME")]
    password_env: Option<String>,
    /// Accept .xls files that link a workbook of up to N sheets (default
    /// 256, at most 65535). Raise it only for trusted input.
    #[arg(long, global = true, value_name = "N")]
    xls_max_external_sheets: Option<usize>,
    /// Accept .xls files that cache up to N cell values of the workbooks
    /// they link to (default 65536, at most 16777216). Raise it only for
    /// trusted input.
    #[arg(long, global = true, value_name = "N")]
    xls_max_cached_cells: Option<usize>,
    /// Save .xlsx files whose parts hold up to N XML attributes each
    /// (default 250000, at most 1000000).
    #[arg(long, global = true, value_name = "N")]
    xml_attribute_limit: Option<usize>,
    #[command(subcommand)]
    pub(crate) command: Command,
}

impl Cli {
    pub(crate) fn parse_ordered() -> Result<Self, clap::Error> {
        let mut matches = Self::command().try_get_matches()?;
        // Capture positions before clap moves the values into separate vectors.
        let mut before_clear = Vec::new();
        if let Some(("set", set)) = matches.subcommand()
            && let Some(clears) = set.indices_of("clear")
        {
            let mut props = set.indices_of("props").into_iter().flatten().peekable();
            for clear in clears {
                let mut count = 0;
                while props.next_if(|&i| i < clear).is_some() {
                    count += 1;
                }
                before_clear.push(count);
            }
        }
        let mut cli = Self::from_arg_matches_mut(&mut matches)?;
        if let Command::Set(set) = &mut cli.command {
            set.before_clear = before_clear;
        }
        Ok(cli)
    }

    /// Whether `--json` was given.
    pub(crate) const fn json(&self) -> bool {
        self.json
    }

    /// Record the limits `--xls-max-external-sheets`,
    /// `--xls-max-cached-cells` and `--xml-attribute-limit` select.
    pub(crate) fn install_limits(&self) -> litchi_ops::Result<()> {
        if self.password_env.is_some() && matches!(self.command, Command::Create(_)) {
            return Err(litchi_ops::Error::new(
                litchi_ops::Code::InvalidArgument,
                "--password-env unlocks an existing file and cannot protect a new one",
            ));
        }
        crate::limits::install(
            self.xls_max_external_sheets,
            self.xls_max_cached_cells,
            self.xml_attribute_limit,
            self.password_env.clone(),
        )
    }
}

/// The verbs.
#[derive(Debug, Subcommand)]
pub(crate) enum Command {
    /// Convert an Office document to the format named by the output extension.
    Convert(Convert),
    /// Create a blank document; the type comes from `--type` or the
    /// extension.
    Create(Create),
    /// Save an unlocked OOXML file, optionally changing its password.
    Save(Save),
    /// Print the node at a path.
    Get(Get),
    /// Print every node a selector matches.
    Query(Query),
    /// Render a document view: text, annotated, outline, stats or issues.
    View(View),
    /// Export the file as Markdown.
    Markdown(Markdown),
    /// Set properties on the node at a path, or on every match of a scoped
    /// selector.
    #[command(visible_alias = "replace")]
    Set(Set),
    /// Add a new element under a parent.
    Add(Add),
    /// Remove the node at a path.
    Remove(Remove),
    /// Move a node to another position or parent.
    Move(Move),
    /// Swap two nodes.
    Swap(Swap),
    /// Run a JSON array of OfficeCLI batch items. Interleave writes with
    /// get, query, view, raw, validate or dump. Each read sees earlier edits
    /// and returns its standalone JSON in the indexed item's output field.
    Batch(Batch),
    /// Print what a file or a format supports.
    Capabilities(Capabilities),
    /// Print a format's property registry: every element's properties with
    /// type, unit, values, aliases, constraint and get/set/add flags.
    Schema(Schema),
    /// Import CSV/TSV data into a worksheet.
    Import(crate::import_eval::Import),
    /// Evaluate one cell: its value, cached formula result or computed
    /// result.
    Evaluate(crate::import_eval::Evaluate),
    /// Recalculate every formula and compare it with its cached value.
    Recalculate(crate::import_eval::Recalculate),
    /// Fill a template's `{{key}}` placeholders (DOCX, PPTX, XLSX, XLSB,
    /// DOC, PPT, XLS, RTF and the ODF text, presentation and spreadsheet
    /// formats) and Word merge fields from JSON or CSV data, one output per
    /// record.
    Merge(crate::merge::Merge),
    /// Recompute derived field results: DOCX tables of contents and
    /// fields, PPTX slide numbers and dates, workbook formula caches.
    Refresh(crate::refresh::Refresh),
    /// Write the document out as a replayable OfficeCLI v2 batch (a JSON
    /// array `batch` reads).
    Dump(Dump),
    /// Print a package part's XML, or list the parts.
    Raw(Raw),
    /// Edit the XML of one part at every element an XPath matches
    /// (OfficeCLI `raw-set`).
    #[command(name = "raw-set")]
    RawSet(RawSet),
    /// Add a package part with its content type and relationship, and print
    /// its relationship id (OfficeCLI `add-part`).
    #[command(name = "add-part")]
    AddPart(AddPart),
    /// Check the package structure read-only: ingress, content types,
    /// relationships and their targets, XML well-formedness and the format
    /// owner's checks. Exits 1 when an error is found.
    Validate(Validate),
}

/// Markdown export arguments.
#[derive(Debug, Args)]
pub(crate) struct Markdown {
    /// Source file.
    pub(crate) file: PathBuf,
    /// Write a CommonMark hard break for each manual line break.
    #[arg(long)]
    pub(crate) hard_breaks: bool,
    /// Write a .md file or a .zip containing Markdown and its images.
    #[arg(short, long, value_name = "PATH")]
    pub(crate) output: Option<PathBuf>,
    /// Write images to a sibling assets directory instead of packing a ZIP.
    #[arg(long, requires = "output")]
    pub(crate) no_pack: bool,
    /// Keep original metafiles instead of converting them to SVG or PNG.
    #[arg(long)]
    pub(crate) no_convert_images: bool,
    /// Retain empty links and image placeholders.
    #[arg(long)]
    pub(crate) keep_empty: bool,
    /// Keep the preview image of an equation written as LaTeX (skipped by default).
    #[arg(long)]
    pub(crate) keep_equation_previews: bool,
    /// Select inline and display math delimiters.
    #[arg(long, value_enum, default_value = "dollar")]
    pub(crate) math: Math,
    /// Replace the output file and any image files written by this export.
    #[arg(long, requires = "output")]
    pub(crate) force: bool,
}

#[derive(Debug, Clone, Copy, ValueEnum)]
pub(crate) enum Math {
    Dollar,
    Latex,
}

/// Cross-format conversion arguments.
#[derive(Debug, Args)]
pub(crate) struct Convert {
    /// Source document.
    pub(crate) input: PathBuf,
    /// Destination document. Its extension selects the target format.
    pub(crate) output: PathBuf,
    /// Upgrade an Excel 4.0 or Excel 5.0/95 workbook to a new BIFF8 .xls file and list its findings.
    #[arg(long)]
    pub(crate) upgrade_biff8: bool,
    /// Refuse conversions that would report a fidelity finding.
    #[arg(long)]
    pub(crate) fail_on_loss: bool,
    /// Skip the output fidelity check. For DOC to DOCX, this also skips the
    /// read-back that can reject unreadable generated DOCX content.
    #[arg(long)]
    pub(crate) no_verify_output: bool,
}

/// What `set`, `add` and `batch` do with a property the target does not
/// support (`--unsupported`).
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq, ValueEnum)]
pub(crate) enum UnsupportedArg {
    /// Refuse the whole command (`unsupported_property`, exit 4).
    #[default]
    Refuse,
    /// OfficeCLI's behaviour: apply the other properties, print a warning
    /// for each skipped one and exit 9.
    Warn,
}

/// The property policy shared by the property-taking writes.
#[derive(Debug, Args)]
pub(crate) struct Policy {
    /// What to do with a property the target does not support: `refuse`
    /// the command (the default) or `warn`, applying the rest as OfficeCLI
    /// does and exiting 9.
    #[arg(long, value_enum, value_name = "POLICY", default_value_t = UnsupportedArg::Refuse)]
    pub(crate) unsupported: UnsupportedArg,
}

/// Where a write publishes its result.
#[derive(Debug, Args)]
pub(crate) struct Output {
    /// Save to this path instead of replacing the input file.
    #[arg(long, value_name = "FILE")]
    pub(crate) out: Option<PathBuf>,
}

#[derive(Debug, Args)]
pub(crate) struct Save {
    /// The encrypted document.
    pub(crate) file: PathBuf,
    /// Replace the password with the value of this environment variable.
    #[arg(long, value_name = "NAME", conflicts_with = "remove_password")]
    pub(crate) new_password_env: Option<String>,
    /// Explicitly save a plaintext copy.
    #[arg(long)]
    pub(crate) remove_password: bool,
    #[command(flatten)]
    pub(crate) output: Output,
}

/// Placement options shared by `add` and `move`.
#[derive(Debug, Args)]
pub(crate) struct Position {
    /// Zero-based position among the parent's children (OfficeCLI
    /// `--index`; `--at` is accepted as the same option).
    #[arg(long, visible_alias = "at", value_name = "N", conflicts_with_all = ["after", "before"])]
    pub(crate) index: Option<i32>,
    /// Insert immediately after the element at this path.
    #[arg(long, value_name = "PATH", conflicts_with = "before")]
    pub(crate) after: Option<String>,
    /// Insert immediately before the element at this path.
    #[arg(long, value_name = "PATH")]
    pub(crate) before: Option<String>,
}

#[derive(Debug, Args)]
pub(crate) struct Create {
    /// The file to create.
    pub(crate) file: PathBuf,
    /// Create a document from a DOTX, DOTM, XLTX, XLTM, POTX or POTM template.
    #[arg(long, value_name = "TEMPLATE", conflicts_with_all = ["kind","strict"])]
    pub(crate) from: Option<PathBuf>,
    /// Request Strict OOXML (unsupported, litchi writes Transitional).
    #[arg(long)]
    pub(crate) strict: bool,
    /// The document or template type (docx, xltx, pot, ...). Defaults to the extension.
    #[arg(long = "type", value_name = "TYPE")]
    pub(crate) kind: Option<String>,
    /// Initial document properties, using the same keys as set on /metadata.
    #[arg(long = "prop", value_name = "KEY=VALUE")]
    pub(crate) props: Vec<String>,
    #[command(flatten)]
    pub(crate) policy: Policy,
    /// Replace an existing file instead of refusing it.
    #[arg(long)]
    pub(crate) force: bool,
}

#[derive(Debug, Args)]
pub(crate) struct Get {
    /// The document.
    pub(crate) file: PathBuf,
    /// The node path, for example `/body/p[1]`; `/` is the root.
    #[arg(default_value = "/")]
    pub(crate) path: String,
    /// Child levels to list below the node (0 lists none).
    #[arg(long, default_value_t = 1)]
    pub(crate) depth: u32,
    /// Save a picture or embedded file. For a selector, give a directory.
    #[arg(long, value_name = "PATH", conflicts_with = "depth")]
    pub(crate) save: Option<PathBuf>,
    /// Maximum total saved bytes (default 512 MiB). Raise only for trusted inputs.
    #[arg(long, requires = "save", value_name = "N")]
    pub(crate) max_extract_bytes: Option<u64>,
    /// Replace existing extracted files.
    #[arg(long, requires = "save")]
    pub(crate) force: bool,
}

#[derive(Debug, Args)]
pub(crate) struct Query {
    /// The document.
    pub(crate) file: PathBuf,
    /// A CSS-like selector, for example `p[style=Heading1]`.
    pub(crate) selector: String,
    /// Stop after this many matches.
    #[arg(long, value_name = "N")]
    pub(crate) limit: Option<usize>,
    /// Child levels to list below each match (0 lists none).
    #[arg(long, default_value_t = 1)]
    pub(crate) depth: u32,
}

#[derive(Debug, Args)]
pub(crate) struct View {
    /// The document.
    pub(crate) file: PathBuf,
    /// The view mode, positionally as OfficeCLI takes it.
    #[arg(value_name = "MODE", conflicts_with = "mode")]
    pub(crate) positional_mode: Option<String>,
    /// The view mode: text, annotated, outline, stats or issues (default
    /// text).
    #[arg(long, value_name = "MODE")]
    pub(crate) mode: Option<String>,
}

#[derive(Debug, Args)]
pub(crate) struct Set {
    /// The document.
    pub(crate) file: PathBuf,
    /// The node path or scoped selector.
    pub(crate) path: String,
    /// Repeat `key=value` for several properties. A numeric cell `value=3` writes a number.
    /// Use `type=string` to keep the spelling as text.
    #[arg(
        long = "prop",
        value_name = "KEY=VALUE",
        required_unless_present_any = ["find", "replace", "clear"]
    )]
    pub(crate) props: Vec<String>,
    /// Remove a direct property. Repeat for several keys marked clearable in the schema.
    #[arg(long, value_name = "KEY", value_parser = clap::builder::NonEmptyStringValueParser::new())]
    pub(crate) clear: Vec<String>,
    /// Number of --prop values since the preceding clear, in argument order.
    #[arg(skip)]
    pub(crate) before_clear: Vec<usize>,
    /// Text to find: the same as `--prop find=TEXT` (OfficeCLI's option).
    #[arg(long, value_name = "TEXT")]
    pub(crate) find: Option<String>,
    /// Replacement for `--find` matches: the same as `--prop replace=TEXT`.
    #[arg(long, value_name = "TEXT")]
    pub(crate) replace: Option<String>,
    #[command(flatten)]
    pub(crate) policy: Policy,
    #[command(flatten)]
    pub(crate) output: Output,
}

#[derive(Debug, Args)]
pub(crate) struct Add {
    /// The document.
    pub(crate) file: PathBuf,
    /// The parent path, for example `/body` or `/Sheet1`. In DOCX, adding
    /// after the last hyperlink run under a paragraph puts text outside the
    /// link. Use the hyperlink as parent to keep it clickable.
    pub(crate) parent: String,
    /// The element type, for example paragraph, run, sheet, slide, shape.
    #[arg(
        long = "type",
        value_name = "TYPE",
        required_unless_present = "from",
        conflicts_with = "from"
    )]
    pub(crate) kind: Option<String>,
    /// Copy the element at this path instead of creating a new one of a
    /// type (OfficeCLI `--from`).
    #[arg(long, value_name = "PATH")]
    pub(crate) from: Option<String>,
    /// Repeat `key=value` for several properties. A numeric cell `value=3` writes a number.
    /// Use `type=string` to keep the spelling as text.
    #[arg(long = "prop", value_name = "KEY=VALUE")]
    pub(crate) props: Vec<String>,
    #[command(flatten)]
    pub(crate) position: Position,
    #[command(flatten)]
    pub(crate) policy: Policy,
    #[command(flatten)]
    pub(crate) output: Output,
}

#[derive(Debug, Args)]
pub(crate) struct Remove {
    /// The document.
    pub(crate) file: PathBuf,
    /// The node path or scoped selector.
    pub(crate) path: String,
    /// A property assignment `key=value` for the removal (OfficeCLI takes
    /// revision attributes here); repeat for several.
    #[arg(long = "prop", value_name = "KEY=VALUE")]
    pub(crate) props: Vec<String>,
    /// Shift neighboring XLS and XLSX cells left or up after deletion.
    #[arg(long)]
    pub(crate) shift: Option<String>,
    #[command(flatten)]
    pub(crate) policy: Policy,
    #[command(flatten)]
    pub(crate) output: Output,
}

#[derive(Debug, Args)]
pub(crate) struct Move {
    /// The document.
    pub(crate) file: PathBuf,
    /// The node to move.
    pub(crate) path: String,
    /// The new parent; without it the node moves among its siblings.
    #[arg(long, value_name = "PATH")]
    pub(crate) to: Option<String>,
    /// In DOCX, set properties on the moved element in the same command.
    #[arg(long = "prop", value_name = "KEY=VALUE")]
    pub(crate) props: Vec<String>,
    #[command(flatten)]
    pub(crate) policy: Policy,
    #[command(flatten)]
    pub(crate) position: Position,
    #[command(flatten)]
    pub(crate) output: Output,
}

#[derive(Debug, Args)]
pub(crate) struct Swap {
    /// The document.
    pub(crate) file: PathBuf,
    /// The first node.
    pub(crate) path1: String,
    /// The second node.
    pub(crate) path2: String,
    #[command(flatten)]
    pub(crate) output: Output,
}

#[derive(Debug, Args)]
pub(crate) struct Batch {
    /// The document.
    pub(crate) file: PathBuf,
    /// A JSON file holding the items; `-` reads standard input.
    #[arg(
        long,
        value_name = "FILE",
        conflicts_with = "commands",
        required_unless_present = "commands"
    )]
    pub(crate) input: Option<PathBuf>,
    /// The items as inline JSON.
    #[arg(long, value_name = "JSON")]
    pub(crate) commands: Option<String>,
    /// Discard every change when any item fails (the default).
    #[arg(long, conflicts_with = "best_effort")]
    pub(crate) atomic: bool,
    /// Apply the items that succeed, report the ones that fail, and exit 9
    /// when any failed. Never the default.
    #[arg(long)]
    pub(crate) best_effort: bool,
    #[command(flatten)]
    pub(crate) policy: Policy,
    #[command(flatten)]
    pub(crate) output: Output,
}

#[derive(Debug, Args)]
pub(crate) struct Capabilities {
    /// A document whose capabilities (including its open state) to print.
    #[arg(conflicts_with = "format", required_unless_present = "format")]
    pub(crate) file: Option<PathBuf>,
    /// A format whose static capabilities to print, for example docx.
    #[arg(long, value_name = "TYPE")]
    pub(crate) format: Option<String>,
}

#[derive(Debug, Args)]
pub(crate) struct Schema {
    /// The format whose registry to print, for example docx.
    #[arg(value_name = "TYPE")]
    pub(crate) format: String,
}

#[derive(Debug, Args)]
pub(crate) struct Dump {
    /// The document.
    pub(crate) file: PathBuf,
    /// The subtree to dump; only `/`, the whole document, is supported.
    #[arg(default_value = "/")]
    pub(crate) path: String,
    /// The output format; only `batch`.
    #[arg(long, value_name = "FORMAT", default_value = "batch")]
    pub(crate) format: String,
    /// Write the batch to this file instead of standard output (`-` is
    /// standard output).
    #[arg(long, short = 'o', value_name = "FILE")]
    pub(crate) out: Option<PathBuf>,
}

#[derive(Debug, Args)]
pub(crate) struct Raw {
    /// The document.
    pub(crate) file: PathBuf,
    /// The part: a part name (`/word/document.xml`) or an alias
    /// (`/document`, `/styles`, `/slide[1]`, `/Sheet1`, `/content`).
    /// Without it, the parts are listed.
    pub(crate) part: Option<String>,
    /// Write the part's bytes to this file instead of printing them.
    #[arg(long, short = 'o', value_name = "FILE")]
    pub(crate) out: Option<PathBuf>,
}

#[derive(Debug, Args)]
pub(crate) struct RawSet {
    /// The document.
    pub(crate) file: PathBuf,
    /// The part: a part name or an alias, as for `raw`.
    pub(crate) part: String,
    /// The XPath of the elements to edit, for example `//w:body`.
    #[arg(long, value_name = "XPATH")]
    pub(crate) xpath: String,
    /// append, prepend, insertbefore, insertafter, replace, remove or
    /// setattr.
    #[arg(long, value_name = "ACTION")]
    pub(crate) action: String,
    /// The XML fragment, or `name=value` for setattr.
    #[arg(long, value_name = "XML")]
    pub(crate) xml: Option<String>,
    #[command(flatten)]
    pub(crate) output: Output,
}

#[derive(Debug, Args)]
pub(crate) struct AddPart {
    /// The document.
    pub(crate) file: PathBuf,
    /// The part the new one is related from: a part name or alias, or `/`
    /// for the package itself.
    pub(crate) parent: String,
    /// The part type: chart, header or footer (OfficeCLI's), or custom with
    /// `--content-type`, `--relationship`, `--name` and `--data`.
    #[arg(long = "type", value_name = "TYPE")]
    pub(crate) kind: String,
    /// The new part's name (required for custom parts).
    #[arg(long, value_name = "PART")]
    pub(crate) name: Option<String>,
    /// A custom part's content type.
    #[arg(long, value_name = "TYPE")]
    pub(crate) content_type: Option<String>,
    /// A custom part's relationship type.
    #[arg(long, value_name = "URI")]
    pub(crate) relationship: Option<String>,
    /// A file holding a custom part's payload.
    #[arg(long, value_name = "FILE")]
    pub(crate) data: Option<PathBuf>,
    #[command(flatten)]
    pub(crate) output: Output,
}

#[derive(Debug, Args)]
pub(crate) struct Validate {
    /// The document.
    pub(crate) file: PathBuf,
}

#[cfg(test)]
mod tests {
    use clap::CommandFactory as _;

    #[test]
    fn import_help_names_the_numbers_table_and_origin() {
        let mut command = super::Cli::command();
        let help = command
            .find_subcommand_mut("import")
            .unwrap()
            .render_long_help()
            .to_string();
        assert!(help.contains("Numbers"));
        assert!(help.contains("/sheet[1]/table[1]/B2"));
        assert!(help.contains("fit"));
    }

    #[test]
    fn grammar_is_consistent() {
        super::Cli::command().debug_assert();
    }
}
