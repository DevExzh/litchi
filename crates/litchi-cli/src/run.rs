//! One function per verb, each a direct call into `litchi-ops`.

mod equations;

use std::collections::BTreeMap;
use std::io::{Read as _, Write};
use std::path::{Path, PathBuf};

use litchi_ops::batch::{BatchItem, ItemResult, Options, SourceLimits, Unsupported};
use litchi_ops::capabilities::Capabilities;
use litchi_ops::conversion::{Category, Finding, Location, Reason, Severity};
use litchi_ops::node::ViewOptions;
use litchi_ops::view::Mode;
use litchi_ops::{BatchMode, Code, Error, File, Overwrite, Props, Result, SaveTo};

use crate::cli::{self, Cli, Command};
use crate::render::{self, ItemJson, Report, Summary};
use crate::{exit, formats};

#[derive(serde::Serialize)]
struct ConvertJson<'a> {
    path: String,
    target: &'static str,
    findings_retained: usize,
    findings_omitted: u64,
    #[serde(skip_serializing_if = "Vec::is_empty")]
    warnings: Vec<ConvertWarning<'a>>,
    #[serde(skip_serializing_if = "Option::is_none")]
    findings: Option<&'a [Finding]>,
    #[serde(skip_serializing_if = "Option::is_none")]
    converted: Option<BTreeMap<Category, u64>>,
}

/// Runs the parsed command line, writing its result to `out`, and returns
/// the exit status of a run that did not fail outright.
pub(crate) fn run(cli: Cli, out: &mut impl Write) -> Result<u8> {
    let json = cli.json();
    match cli.command {
        Command::Convert(args) => convert(&args, json, out),
        Command::Create(args) => create(&args, json, out),
        Command::Save(args) => {
            let file = crate::limits::open(&args.file)?;
            let mut options = crate::limits::save_options();
            if let Some(name) = &args.new_password_env {
                options = options.reencrypt(crate::limits::password(name)?);
            } else if args.remove_password {
                options = options.remove_password();
            }
            let saved = file.save_with(
                args.output
                    .out
                    .as_deref()
                    .map_or(SaveTo::Origin, SaveTo::Path),
                &options,
            )?;
            let omitted = "Password removed. The plain package omits all outer compound-file streams and storages.";
            if json {
                let mut report = serde_json::json!({"path": saved.path.display().to_string(), "bytes": saved.bytes});
                if args.remove_password {
                    report["warning"] = omitted.into();
                }
                render::json(out, &report)?;
            } else {
                writeln!(out, "saved {}", saved.path.display())
                    .map_err(|error| render::io(&error))?;
                if args.remove_password {
                    writeln!(out, "{omitted}").map_err(|error| render::io(&error))?;
                }
            }
            Ok(exit::OK)
        },
        Command::Get(args) => get(&args, json, out),
        Command::Query(args) => query(&args, json, out),
        Command::View(args) => view(&args, json, out),
        Command::Markdown(args) => markdown(&args, json, out),
        Command::Capabilities(args) => capabilities(&args, json, out),
        Command::Schema(args) => schema(&args, json, out),
        Command::Set(args) => {
            let mut item = BatchItem::new("set");
            item.path = Some(args.path.as_str().into());
            item.props = Some(set_props(&args)?);
            write(
                &args.file,
                item,
                args.policy.unsupported,
                &args.output,
                "set",
                json,
                out,
            )
        },
        Command::Add(args) => {
            let mut item = BatchItem::new("add");
            item.parent = Some(args.parent.as_str().into());
            item.kind = args.kind.as_deref().map(Into::into);
            item.from = args.from.as_deref().map(Into::into);
            if !args.props.is_empty() {
                item.props = Some(props(&args.props)?);
            }
            position(&mut item, &args.position);
            write(
                &args.file,
                item,
                args.policy.unsupported,
                &args.output,
                "add",
                json,
                out,
            )
        },
        Command::Remove(args) => {
            let mut item = BatchItem::new("remove");
            item.path = Some(args.path.as_str().into());
            if !args.props.is_empty() {
                item.props = Some(props(&args.props)?);
            }
            if let Some(direction) = &args.shift {
                item.props
                    .get_or_insert_with(Props::new)
                    .push(litchi_ops::Key::wire("shift"), direction.as_str());
            }
            write(
                &args.file,
                item,
                args.policy.unsupported,
                &args.output,
                "remove",
                json,
                out,
            )
        },
        Command::Move(args) => {
            let mut item = BatchItem::new("move");
            item.path = Some(args.path.as_str().into());
            item.to = args.to.as_deref().map(Into::into);
            if !args.props.is_empty() {
                item.props = Some(props(&args.props)?);
            }
            position(&mut item, &args.position);
            write(
                &args.file,
                item,
                args.policy.unsupported,
                &args.output,
                "move",
                json,
                out,
            )
        },
        Command::Swap(args) => {
            let mut item = BatchItem::new("swap");
            item.path = Some(args.path1.as_str().into());
            item.path2 = Some(args.path2.as_str().into());
            write(
                &args.file,
                item,
                cli::UnsupportedArg::Refuse,
                &args.output,
                "swap",
                json,
                out,
            )
        },
        Command::Batch(args) => batch(&args, json, out),
        Command::Import(args) => crate::import_eval::import(&args, json, out),
        Command::Evaluate(args) => crate::import_eval::evaluate(&args, json, out),
        Command::Recalculate(args) => crate::import_eval::recalculate(&args, json, out),
        Command::Merge(args) => crate::merge::merge(&args, json, out),
        Command::Refresh(args) => crate::refresh::refresh(&args, json, out),
        Command::Dump(args) => crate::raw::dump(&args, json, out),
        Command::Raw(args) => crate::raw::raw(&args, json, out),
        Command::RawSet(args) => crate::raw::raw_set(&args, json, out),
        Command::AddPart(args) => crate::raw::add_part(&args, json, out),
        Command::Validate(args) => crate::raw::validate(&args, json, out),
    }
}

#[derive(serde::Serialize)]
struct ConvertWarning<'a> {
    #[serde(flatten)]
    finding: &'a Finding,
    count: u64,
}

/// Each picture sentence once, with the number of pictures or boxes it is about.
fn story_pictures(findings: &[Finding]) -> Vec<(&Finding, u64)> {
    let mut found: Vec<(&Finding, u64)> = Vec::new();
    for finding in findings {
        if matches!(finding.reason, Reason::StoryPicture { .. }) {
            match found.iter_mut().find(|(f, _)| f.reason == finding.reason) {
                Some((_, count)) => *count += 1,
                None => found.push((finding, 1)),
            }
        }
    }
    found
}

fn convert(args: &cli::Convert, json: bool, out: &mut impl Write) -> Result<u8> {
    let file = crate::limits::open(&args.input)?;
    let options = litchi_ops::conversion::Options::new()
        .upgrade_biff8(args.upgrade_biff8)
        .verify_output(!args.no_verify_output)
        .on_loss(if args.fail_on_loss {
            litchi_ops::conversion::OnLoss::Fail
        } else {
            litchi_ops::conversion::OnLoss::Degrade
        });
    let exported = file.export_with(&args.output, &options)?;
    // XLSB exports already aggregate losses by sheet, including pivot losses.
    let show_pivots = file.format() == Some(litchi_core::FileFormat::Xls)
        && exported.target != litchi_core::FileFormat::Xlsb
        && !args.upgrade_biff8;
    // A structural deletion and a change in a flattened story can be
    // settled at different stages of the same conversion.
    let accepted = exported
        .report
        .findings_in(Category::TrackedChanges)
        .filter_map(|f| {
            if let Reason::FormattingProperty { name, count } = f.reason {
                Some((name, count))
            } else {
                None
            }
        })
        .reduce(|(name, total), (next, count)| {
            let summary = if name == next { name } else {
                "some tracked changes could not be preserved. Review the content, formatting and paragraph breaks"
            };
            (summary, total.saturating_add(count))
        })
        .map(|(name, count)| {
            Finding::degraded(
                Category::TrackedChanges,
                Location::Document,
                Reason::FormattingProperty { name, count },
            )
        });
    let failed = equations::summary(exported.target, exported.report.findings());
    let warnings = exported.report.xlsb_warnings().chain(
        exported
            .report
            .findings()
            .iter()
            .filter(|f| {
                ((exported.target == litchi_core::FileFormat::Ppt
                    || (exported.target == litchi_core::FileFormat::Pptx
                        && f.category == Category::Hyperlinks))
                    && matches!(f.reason, Reason::UnmappedSourceItem { .. }))
                    || matches!(
                        f.reason,
                        Reason::UnresolvedDeletion { .. } | Reason::OmittedEquations { .. }
                    )
                    || (f.category == Category::Equations
                        && f.severity == Severity::Dropped
                        && !(failed.is_some() && equations::failed(f)))
                    || (show_pivots && f.category == Category::Pivots)
                    || (matches!(
                        exported.target,
                        litchi_core::FileFormat::Xls | litchi_core::FileFormat::Xlsx
                    ) && matches!(
                        f.category,
                        Category::DataValidation | Category::ConditionalFormatting
                    ) && f.reason == Reason::FormulaNotTranslatable)
            })
            .map(|finding| match finding.reason {
                Reason::OmittedEquations { count, .. } => (finding, count as u64),
                _ => (finding, 1),
            }),
    );
    let warnings = warnings
        .chain(failed)
        .chain(story_pictures(exported.report.findings()))
        .chain(accepted.iter().map(|f| (f, 1)));
    let findings_retained = exported.report.findings().len();
    let findings_omitted = exported.report.omitted_findings();
    if json {
        render::json(
            out,
            &ConvertJson {
                path: exported.path.display().to_string(),
                target: formats::name(exported.target),
                findings_retained,
                findings_omitted,
                warnings: warnings
                    .map(|(finding, count)| ConvertWarning { finding, count })
                    .collect(),
                findings: args.upgrade_biff8.then(|| exported.report.findings()),
                converted: args
                    .upgrade_biff8
                    .then(|| exported.report.converted_counts().collect()),
            },
        )?;
    } else {
        if findings_omitted == 0 {
            writeln!(
                out,
                "converted {} -> {} ({} findings)",
                args.input.display(),
                exported.path.display(),
                findings_retained,
            )
        } else {
            writeln!(
                out,
                "converted {} -> {} ({} findings retained, {} omitted)",
                args.input.display(),
                exported.path.display(),
                findings_retained,
                findings_omitted,
            )
        }
        .map_err(|error| render::io(&error))?;
        for (warning, count) in warnings {
            if failed.is_some() && equations::failed(warning) {
                equations::write(out, warning, count)
            } else if count > 1 && matches!(warning.reason, Reason::StoryPicture { .. }) {
                writeln!(out, "warning {warning} ({count} times)")
            } else if matches!(
                warning.reason,
                Reason::OmittedEquations { .. } | Reason::StoryPicture { .. }
            ) {
                writeln!(out, "warning {warning}")
            } else {
                writeln!(out, "warning {warning} (count {count})")
            }
            .map_err(|error| render::io(&error))?;
        }
        if args.upgrade_biff8 {
            for finding in exported.report.findings() {
                writeln!(out, "{finding}").map_err(|error| render::io(&error))?;
            }
            for (category, count) in exported.report.converted_counts() {
                writeln!(out, "{category:?} converted: {count}")
                    .map_err(|error| render::io(&error))?;
            }
        }
    }
    Ok(exit::OK)
}

/// `--prop key=value` assignments, parsed by `litchi-ops`.
fn props(assignments: &[String]) -> Result<Props<'_>> {
    Props::from_cli(assignments)
}

fn set_props(args: &cli::Set) -> Result<Props<'_>> {
    let assigned = props(&args.props)?;
    if args.clear.is_empty() && args.find.is_none() && args.replace.is_none() {
        return Ok(assigned);
    }
    let mut values = Props::with_capacity(assigned.len() + args.clear.len());
    // OfficeCLI's find and replace shortcuts lead the assignments.
    for (key, value) in [("find", &args.find), ("replace", &args.replace)] {
        if let Some(value) = value {
            values.push(litchi_ops::Key::new(key), value.as_str());
        }
    }
    let mut assigned = assigned.into_iter();
    for (name, &count) in args.clear.iter().zip(&args.before_clear) {
        values.extend(assigned.by_ref().take(count));
        values.push(litchi_ops::Key::new(name), litchi_ops::PropValue::Null);
    }
    values.extend(assigned);
    Ok(values)
}

/// The command-channel options a `--unsupported` policy selects.
fn options(policy: cli::UnsupportedArg) -> Options {
    Options::new().unsupported(match policy {
        cli::UnsupportedArg::Refuse => Unsupported::Refuse,
        cli::UnsupportedArg::Warn => Unsupported::Warn,
    })
}

fn position<'a>(item: &mut BatchItem<'a>, position: &'a cli::Position) {
    item.index = position.index;
    item.after = position.after.as_deref().map(Into::into);
    item.before = position.before.as_deref().map(Into::into);
}

fn missing_type() -> Error {
    Error::new(
        Code::MissingArgument,
        "give the file a supported document or template extension",
    )
    .with_suggestion("or pass --type, for example --type docx")
}

fn create(args: &cli::Create, json: bool, out: &mut impl Write) -> Result<u8> {
    use litchi_ops::{Conformance, CreateOptions, Flavor};
    let mut path = args.file.clone();
    let extension = path.extension().and_then(|s| s.to_str());
    let (file, kind) = if let Some(source) = &args.from {
        let (file, required) = File::from_template(source).map_err(|error| {
            if error.code() == Code::DocumentProtected {
                error.with_suggestion(
                    "save an unsigned, unencrypted copy in Office and use that copy with --from",
                )
            } else {
                error
            }
        })?;
        if extension.is_some_and(|ext| !ext.eq_ignore_ascii_case(required)) {
            return Err(Error::new(
                Code::InvalidArgument,
                format!("this template creates a .{required} file, use a .{required} destination"),
            ));
        }
        (file, required)
    } else {
        let format = match &args.kind {
            Some(name) => formats::parse(name)?,
            None => formats::of_path(&path).ok_or_else(missing_type)?,
        };
        let name = args
            .kind
            .as_deref()
            .or(extension)
            .ok_or_else(missing_type)?;
        let name = name.strip_prefix('.').unwrap_or(name);
        let template = Flavor::template_for_extension(name);
        if let Some(ext) = extension
            && !ext.eq_ignore_ascii_case(name)
            && (template.is_some() || Flavor::template_for_extension(ext).is_some())
        {
            return Err(Error::new(
                Code::InvalidArgument,
                format!("--type {name} conflicts with the .{ext} destination"),
            ));
        }
        let flavor = template.map_or(Flavor::Document, |(_, flavor)| flavor);
        let mut options = CreateOptions::new().flavor(flavor);
        if args.strict {
            options = options.conformance(Conformance::Strict);
        }
        let kind = if flavor == Flavor::Document {
            formats::name(format)
        } else {
            name
        };
        (litchi_ops::create_with(format, &options)?, kind)
    };
    let kind = kind.to_ascii_lowercase();
    if path.extension().is_none() {
        path.set_extension(&kind);
    }
    if let Some(source) = &args.from
        && path.try_exists()?
        && litchi_core::atomic::same_file(source, &path)?
    {
        return Err(Error::new(
            Code::InvalidArgument,
            "the template and destination refer to the same file",
        )
        .with_suggestion("choose a different destination for the new document"));
    }
    let overwrite = if args.force {
        Overwrite::Replace
    } else {
        Overwrite::Refuse
    };
    let initial = if args.props.is_empty() {
        None
    } else {
        let mut item = BatchItem::new("set");
        item.path = Some("/metadata".into());
        item.props = Some(props(&args.props)?);
        Some(file.apply_with(item, &options(args.policy.unsupported))?)
    };
    let (file, warnings) = initial.as_ref().map_or((&file, &[][..]), |commit| {
        (commit.file(), commit.value().warnings.as_ref())
    });
    let saved = file
        .save_with(
            SaveTo::Path(&path),
            &crate::limits::save_options().overwrite(overwrite),
        )
        .map_err(|error| match error.code() {
            Code::FileExists => Error::new(
                Code::FileExists,
                format!("destination already exists: {}", path.display()),
            ),
            Code::FileNotFound => Error::new(
                Code::FileNotFound,
                format!("destination folder does not exist for {}", path.display()),
            ),
            _ => error,
        })?;
    if json {
        let mut result = serde_json::json!({
            "path": saved.path.display().to_string(),
            "type": kind,
            "bytes": saved.bytes,
        });
        if !warnings.is_empty() {
            result["warnings"] = serde_json::json!(
                warnings
                    .iter()
                    .map(render::ErrorJson::of)
                    .collect::<Vec<_>>()
            );
        }
        render::json(out, &result)?;
    } else {
        render::warnings(warnings);
        writeln!(out, "created {}", saved.path.display()).map_err(|error| render::io(&error))?;
    }
    Ok(if partial(args.policy.unsupported, warnings) {
        exit::PARTIAL
    } else {
        exit::OK
    })
}

// RTF cell paragraphs, worksheet effects and ODT labels add several lines per node.
// Keep their properties together when writing to line-buffered stdout.
fn node_output<'a, W: Write>(
    out: &'a mut W,
    node: Option<&litchi_ops::node::Node<'_>>,
) -> std::io::BufWriter<&'a mut W> {
    let buffered = node.is_some_and(|n| {
        n.as_rtf().is_some() && n.kind() == litchi_ops::ElementKind::Cell
            || n.as_odt().is_some()
                && matches!(
                    n.kind(),
                    litchi_ops::ElementKind::Paragraph | litchi_ops::ElementKind::Heading
                )
            || n.as_xlsx().is_some()
                && matches!(
                    n.kind(),
                    litchi_ops::ElementKind::Shape | litchi_ops::ElementKind::Picture
                )
    });
    std::io::BufWriter::with_capacity(if buffered { 8192 } else { 0 }, out)
}

fn view_warning(file: &File) {
    if let File::Pages(owner) | File::Keynote(owner) | File::Numbers(owner) = file
        && let Some(warning) = owner.view_warning()
    {
        render::warnings(std::slice::from_ref(warning));
    }
}

fn get(args: &cli::Get, json: bool, out: &mut impl Write) -> Result<u8> {
    let file = crate::limits::open(&args.file)?;
    if let Some(path) = &args.save {
        if path == Path::new("-") {
            return Err(Error::new(
                Code::InvalidArgument,
                "--save requires a filename or directory. Use ./- to name a file literally -",
            ));
        }
        let mode = if args.force {
            Overwrite::Replace
        } else {
            Overwrite::Refuse
        };
        let report = file.extract_with_limit(
            &args.path,
            path,
            mode,
            args.max_extract_bytes
                .unwrap_or(litchi_ops::extraction::DEFAULT_MAX_BYTES),
        )?;
        if json {
            render::json(out, &report)?;
        } else {
            for file in &report.saved {
                writeln!(out, "saved {} to {}", file.node, file.path.display())
                    .map_err(|e| render::io(&e))?;
            }
            for issue in &report.skipped {
                writeln!(
                    out,
                    "skipped {} ({}) {}",
                    issue.node,
                    issue.code.as_str(),
                    issue.reason
                )
                .map_err(|e| render::io(&e))?;
            }
            if let Some(issue) = &report.stopped {
                writeln!(
                    out,
                    "stopped at {} ({}) {}",
                    issue.node,
                    issue.code.as_str(),
                    issue.reason
                )
                .map_err(|e| render::io(&e))?;
            }
        }
        return Ok(match report.stopped {
            Some(issue) => exit::of(issue.code),
            None if !report.skipped.is_empty() => exit::PARTIAL,
            None => exit::OK,
        });
    }
    let node = file.get(args.path.as_str())?;
    let mut out = node_output(out, Some(&node));
    let view = node.view_with(ViewOptions::default().depth(args.depth));
    if json {
        if let Some(iwork) = node.as_iwork() {
            iwork.preflight_view(view.options())?;
        }
        render::view_json(&mut out, &view)?;
    } else {
        render::node_text(&mut out, &view, 0)?;
    }
    out.flush().map_err(|error| render::io(&error))?;
    view_warning(&file);
    Ok(exit::OK)
}

fn query(args: &cli::Query, json: bool, out: &mut impl Write) -> Result<u8> {
    let file = crate::limits::open(&args.file)?;
    let mut matches = file.query(args.selector.as_str())?;
    if let Some(limit) = args.limit {
        matches = matches.limit(limit);
    }
    let options = ViewOptions::default().depth(args.depth);
    let nodes = matches.collect::<Result<Vec<_>>>()?;
    if nodes.is_empty()
        && matches!(&file, File::Pptx(_))
        && ["model3d", "3dmodel", "glb", "model"]
            .iter()
            .any(|name| args.selector.trim().eq_ignore_ascii_case(name))
    {
        eprintln!(
            "hint: model3d lists top-level models only. Ungroup grouped models in PowerPoint to address them individually."
        );
    }
    let mut out = node_output(out, nodes.first());
    if json {
        if matches!(&file, File::Pages(_) | File::Keynote(_) | File::Numbers(_)) {
            for node in &nodes {
                if let Some(iwork) = node.as_iwork() {
                    iwork.preflight_view(options)?;
                }
            }
        }
        render::nodes_json(&mut out, &nodes, options)?;
    } else {
        for node in &nodes {
            render::node_text(&mut out, &node.view_with(options), 0)?;
        }
        writeln!(out, "{} matches", nodes.len()).map_err(|error| render::io(&error))?;
    }
    out.flush().map_err(|error| render::io(&error))?;
    view_warning(&file);
    Ok(exit::OK)
}

fn markdown(args: &cli::Markdown, json: bool, out: &mut impl Write) -> Result<u8> {
    use litchi_ops::markdown::{EquationStyle, LineBreakStyle, MarkdownExport, MarkdownOptions};
    let mut options = MarkdownOptions::new().with_equation_style(match args.math {
        cli::Math::Dollar => EquationStyle::Dollar,
        cli::Math::Latex => EquationStyle::LaTeX,
    });
    if args.hard_breaks {
        options.line_break_style = LineBreakStyle::Hard;
    }
    let mut export = MarkdownExport::new();
    export.on_image_limit = Some(|| {
        eprintln!(
            "warning: the 64 MiB Markdown image budget was reached. Some pictures were omitted or equations kept as pictures."
        )
    });
    export.external_images = args.output.is_some();
    export.omit_empty = !args.keep_empty;
    export.omit_equation_previews = !args.keep_equation_previews;
    export.convert_image = (!args.no_convert_images).then_some(crate::markdown::convert_image);
    let (output, warnings) =
        crate::limits::open(&args.file)?.export_markdown_with_warnings(&options, &export)?;
    if !json {
        render::warnings(&warnings);
    }
    if let Some(path) = &args.output {
        let path = crate::markdown::save(path, &output, !args.no_pack, args.force)?;
        if json {
            let result = serde_json::json!({
                "path": path.display().to_string(),
                "format": path.extension().and_then(|ext| ext.to_str()),
                "assets": output.assets.len(),
            });
            markdown_json(out, result, &warnings)?;
        } else {
            writeln!(out, "wrote {}", path.display()).map_err(|error| render::io(&error))?;
        }
    } else if json {
        markdown_json(out, output.text.into(), &warnings)?;
    } else {
        out.write_all(output.text.as_bytes())
            .map_err(|error| render::io(&error))?;
    }
    Ok(exit::OK)
}

fn markdown_json(
    out: &mut impl Write,
    mut result: serde_json::Value,
    warnings: &[Error],
) -> Result<()> {
    if !warnings.is_empty() {
        if result.is_string() {
            let text = result;
            result = serde_json::json!({});
            result["text"] = text;
        }
        result["warnings"] = serde_json::Value::Array(
            warnings
                .iter()
                .map(|w| serde_json::json!({"code": w.code().as_str(), "error": w.message()}))
                .collect(),
        );
    }
    render::json(out, &result)
}

fn view(args: &cli::View, json: bool, out: &mut impl Write) -> Result<u8> {
    let name = args
        .positional_mode
        .as_deref()
        .or(args.mode.as_deref())
        .unwrap_or("text");
    if name
        .split('/')
        .nth(1)
        .is_some_and(|step| name.starts_with('/') && step.eq_ignore_ascii_case("metadata"))
    {
        return get(
            &cli::Get {
                file: args.file.clone(),
                path: name.to_owned(),
                depth: 0,
                save: None,
                max_extract_bytes: None,
                force: false,
            },
            json,
            out,
        );
    }
    let mode = Mode::parse(name).ok_or_else(|| {
        Error::new(Code::InvalidArgument, format!("unknown view mode `{name}`"))
            .with_suggestion("use text, annotated, outline, stats or issues")
    })?;
    let file = crate::limits::open(&args.file)?;
    if matches!(mode, Mode::Text | Mode::Annotated)
        && let File::Rtf(rtf) = &file
        && let Some(warning) = rtf.equation_warning()
    {
        render::warnings(&[warning]);
    }
    if json {
        let mut buffer = std::io::BufWriter::new(out);
        file.view_json(mode)?
            .write_pretty(&mut buffer)
            .and_then(|()| writeln!(buffer))
            .and_then(|()| buffer.flush())
            .map_err(|error| render::io(&error))?;
    } else {
        let text = file.view(mode)?;
        out.write_all(text.as_bytes())
            .map_err(|error| render::io(&error))?;
        if !text.is_empty() && !text.ends_with('\n') {
            writeln!(out).map_err(|error| render::io(&error))?;
        }
    }
    Ok(exit::OK)
}

fn capabilities(args: &cli::Capabilities, json: bool, out: &mut impl Write) -> Result<u8> {
    let capabilities = match (&args.file, &args.format) {
        (Some(path), _) => crate::limits::open(path)?.capabilities(),
        (None, Some(format)) => Capabilities::of(formats::parse(format)?),
        (None, None) => {
            return Err(Error::new(
                Code::MissingArgument,
                "capabilities needs a file or --format",
            ));
        },
    };
    if json {
        render::json(out, &capabilities)?;
        return Ok(exit::OK);
    }
    let format = capabilities.format().map_or("unknown", formats::name);
    let mut text = format!(
        "format: {format}\nstate: {}\nverbs:\n",
        capabilities.state().as_str()
    );
    for verb in litchi_ops::capabilities::Verb::ALL {
        text.push_str(&support_line(verb.as_str(), capabilities.verb(verb)));
    }
    text.push_str("views:\n");
    for &mode in Mode::ALL {
        text.push_str(&support_line(mode.name(), capabilities.view(mode)));
    }
    text.push_str("elements:");
    for element in capabilities.elements() {
        text.push(' ');
        text.push_str(element.name());
    }
    text.push('\n');
    out.write_all(text.as_bytes())
        .map_err(|error| render::io(&error))?;
    Ok(exit::OK)
}

fn schema(args: &cli::Schema, json: bool, out: &mut impl Write) -> Result<u8> {
    let schema = litchi_ops::schema(formats::parse(&args.format)?);
    if json {
        render::json(out, &schema)?;
        return Ok(exit::OK);
    }
    let mut text = format!("format: {}\n", formats::name(schema.format()));
    if !schema.registered() {
        text.push_str("registered: no\n");
    }
    for element in schema.elements() {
        text.push_str(element.name());
        if let Some(gap) = element.gap() {
            text.push_str(&format!(" (gap: {})", gap.follow_up()));
        }
        text.push('\n');
        for property in element.properties() {
            let flags: String = [
                ('a', property.add()),
                ('s', property.set()),
                ('g', property.get()),
            ]
            .iter()
            .map(|&(letter, on)| if on { letter } else { '-' })
            .collect();
            text.push_str(&format!(
                "  {} {} {flags}",
                property.name(),
                property.value_type().schema_type()
            ));
            if property.clearable() {
                text.push_str(" clearable");
            }
            let aliases: Vec<_> = property.aliases().collect();
            if !aliases.is_empty() {
                text.push_str(&format!(" aliases={}", aliases.join(",")));
            }
            if let Some(gap) = property.write_gap() {
                text.push_str(&format!(" write-gap={}", gap.follow_up()));
            }
            text.push('\n');
        }
    }
    out.write_all(text.as_bytes())
        .map_err(|error| render::io(&error))?;
    Ok(exit::OK)
}

fn support_line(name: &str, support: litchi_ops::capabilities::Support) -> String {
    use litchi_ops::capabilities::Support;
    match support {
        Support::Supported => format!("  {name}: supported\n"),
        Support::Unsupported { code, reason, .. } => format!("  {name}: {code}: {reason}\n"),
        _ => format!("  {name}: unknown\n"),
    }
}

/// Publishes `file`: to `--out` when given, else in place when it changed.
fn publish(file: &File, changed: bool, output: &cli::Output) -> Result<Option<PathBuf>> {
    match &output.out {
        Some(path) => file
            .save_with(
                SaveTo::Path(Path::new(path)),
                &crate::limits::save_options(),
            )
            .map(|saved| Some(saved.path)),
        None if changed => file
            .save_with(SaveTo::Origin, &crate::limits::save_options())
            .map(|saved| Some(saved.path)),
        None => Ok(None),
    }
}

// The default policy already fails on unsupported properties. Successful
// commands can still carry advisory warnings for ignored chart defaults.
fn partial(policy: cli::UnsupportedArg, warnings: &[Error]) -> bool {
    warnings.iter().any(|warning| {
        // A sort using a prior result did apply the requested ordering.
        warning.code() != Code::RefreshFailed
            && (policy == cli::UnsupportedArg::Warn || warning.code() != Code::UnsupportedProperty)
    })
}

/// A single-command write through the command channel (`File::apply`).
fn write(
    path: &Path,
    item: BatchItem<'_>,
    policy: cli::UnsupportedArg,
    output: &cli::Output,
    verb: &str,
    json: bool,
    out: &mut impl Write,
) -> Result<u8> {
    let file = crate::limits::open(path)?;
    let review = render::review_action(&item);
    let commit = file.apply_with(item, &options(policy))?;
    let warned = partial(policy, &commit.value().warnings);
    if !json {
        render::warnings(&commit.value().warnings);
    }
    let changed = commit.diagnostics().changed();
    let saved = publish(commit.file(), changed, output)?;
    let report = Report {
        results: vec![ItemJson::applied(0, commit.value(), review)],
        summary: Summary {
            total: 1,
            executed: 1,
            succeeded: 1,
            changed,
            saved: saved.map(|path| path.display().to_string()),
            ..Summary::default()
        },
    };
    report.write(out, json, verb)?;
    Ok(if warned { exit::PARTIAL } else { exit::OK })
}

/// Reads the batch payload from `--commands`, `--input FILE` or stdin
/// (`--input -`), bounded by the decoder's input limit.
fn payload(args: &cli::Batch, limits: &SourceLimits) -> Result<Vec<u8>> {
    if let Some(commands) = &args.commands {
        return Ok(commands.as_bytes().to_vec());
    }
    let Some(input) = &args.input else {
        return Err(Error::new(
            Code::MissingArgument,
            "batch needs --input or --commands",
        ));
    };
    // One byte over the limit lets the decoder report `limit_exceeded`.
    let bound = u64::try_from(limits.max_input_bytes())
        .unwrap_or(u64::MAX)
        .saturating_add(1);
    let mut bytes = Vec::new();
    let result = if input.as_os_str() == "-" {
        std::io::stdin().lock().take(bound).read_to_end(&mut bytes)
    } else {
        litchi_core::source::open_input_file(input)
            .and_then(|file| file.take(bound).read_to_end(&mut bytes))
    };
    result.map_err(|error| {
        let code = if error.kind() == std::io::ErrorKind::NotFound {
            Code::FileNotFound
        } else {
            Code::IoError
        };
        Error::new(code, format!("reading the batch input failed: {error}"))
    })?;
    Ok(bytes)
}

fn batch(args: &cli::Batch, json: bool, out: &mut impl Write) -> Result<u8> {
    let limits = SourceLimits::default();
    let bytes = payload(args, &limits)?;
    let items = litchi_ops::batch::from_bytes(&bytes, &limits)?;
    let mode = if args.best_effort {
        BatchMode::BestEffort
    } else {
        BatchMode::Atomic
    };
    let options = options(args.policy.unsupported).mode(mode);
    let file = crate::limits::open(&args.file)?;
    let total = items.len();
    let commit = match file.batch_with(&items, &options) {
        Ok(commit) => commit,
        Err(error) => {
            // An atomic failure discards every item; report which one
            // failed, then fail with its code.
            if let Some(index) = error.item() {
                let report = Report {
                    results: vec![ItemJson::failed(index, &error, items.get(index))],
                    summary: Summary {
                        total,
                        executed: index.saturating_add(1).min(total),
                        succeeded: index.min(total),
                        failed: 1,
                        skipped: total.saturating_sub(index.saturating_add(1)),
                        atomic_rolled_back: true,
                        ..Summary::default()
                    },
                };
                report.write(out, json, "batch")?;
            }
            return Err(error);
        },
    };
    let mut warned = false;
    for result in commit.value() {
        let warnings = match result {
            ItemResult::Applied(applied) => {
                warned |= partial(args.policy.unsupported, &applied.warnings);
                &applied.warnings
            },
            ItemResult::Read(read) => &read.warnings,
            _ => continue,
        };
        if !json {
            render::warnings(warnings);
        }
    }
    let changed = commit.diagnostics().changed();
    let saved = publish(commit.file(), changed, &args.output)?;
    let results: Vec<ItemJson<'_>> = commit
        .value()
        .iter()
        .enumerate()
        .map(|(index, result)| ItemJson::of(index, result, items.get(index)))
        .collect();
    let failed = results.iter().filter(|item| !item.success()).count();
    let report = Report {
        summary: Summary {
            total,
            executed: results.len(),
            succeeded: results.len() - failed,
            failed,
            skipped: total.saturating_sub(results.len()),
            changed,
            saved: saved.map(|path| path.display().to_string()),
            ..Summary::default()
        },
        results,
    };
    report.write(out, json, "batch")?;
    Ok(if failed == 0 && !warned {
        exit::OK
    } else {
        exit::PARTIAL
    })
}

#[test]
fn odt_label_properties_share_the_paragraph_output_buffer() {
    use litchi_ops::{Key, NewNode};
    let doc = litchi_ops::create(litchi_core::FileFormat::Odt)
        .unwrap()
        .add(
            "/body",
            NewNode::wire("paragraph")
                .prop(Key::wire("listStyle"), "ordered")
                .prop(Key::wire("text"), "Item"),
        )
        .unwrap()
        .file;
    let p = doc.get("/body/p[1]").unwrap();
    let mut bytes = Vec::new();
    let mut out = node_output(&mut bytes, Some(&p));
    render::node_text(&mut out, &p.view(), 0).unwrap();
    assert!(out.get_ref().is_empty());
    out.flush().unwrap();
    drop(out);
    assert!(
        String::from_utf8(bytes)
            .unwrap()
            .contains("listStyle=ordered")
    );
}

#[test]
fn rtf_cell_properties_share_the_output_buffer_with_their_paragraph() {
    let doc =
        litchi_ops::open_bytes(br"{\rtf1\trowd\cellx1234\intbl A\cell\row}".as_slice()).unwrap();
    let cell = doc.get("/body/tbl[1]/tr[1]/tc[1]").unwrap();
    let mut bytes = Vec::new();
    let mut out = node_output(&mut bytes, Some(&cell));
    render::node_text(&mut out, &cell.view(), 0).unwrap();
    assert!(out.get_ref().is_empty());
    out.flush().unwrap();
    drop(out);
    assert!(String::from_utf8(bytes).unwrap().contains("align=left"));
}
