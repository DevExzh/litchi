//! Conversion policy and resource limits.

use litchi_core::Budget;

/// What a conversion does when the target cannot hold a construct exactly.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
pub enum OnLoss {
    /// Degrade or drop the construct and record a
    /// [`Finding`](crate::Finding) in the [`Report`](crate::Report).
    #[default]
    Degrade,
    /// Stop with [`Error::LossRefused`](crate::Error::LossRefused) at the
    /// first construct that would be degraded or dropped.
    Fail,
}

/// What a conversion does with a picture whose encoding the target cannot
/// hold, such as PICT in an OOXML package.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Default)]
#[non_exhaustive]
pub enum ImagePolicy {
    /// Re-encode EMF, WMF and PICT pictures as PNG through `litchi-imgconv`,
    /// and record a degraded finding.
    #[default]
    TranscodeToPng,
    /// Drop the picture and record a dropped finding.
    Drop,
}

/// Resource ceilings of one conversion.
///
/// Every ceiling is finite. Exceeding the input or output ceiling stops the
/// conversion with [`Error::LimitExceeded`](crate::Error::LimitExceeded).
/// Each field has a consuming setter of the same name.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub struct Limits {
    /// The largest source document accepted, in bytes.
    pub max_input_bytes: u64,
    /// The largest serialized converted document retained, in bytes.
    ///
    /// The family writer streams into this ceiling before the final artifact
    /// buffer grows beyond it. The ceiling does not bound memory used by a
    /// decoded source model or intermediate semantic structures.
    pub max_output_bytes: u64,
    /// How many findings the report records. Further findings are only
    /// counted ([`Report::omitted_findings`](crate::Report::omitted_findings)).
    pub max_findings: usize,
    /// The aggregate XML attribute budget used while validating generated
    /// OOXML parts and ODS `content.xml`. The ODS writer and target reader
    /// admit up to 1,000,000 attributes per member.
    pub max_xml_attributes: usize,
}

impl Limits {
    /// Default ceiling on the source document size: 512 MiB.
    pub const DEFAULT_MAX_INPUT_BYTES: u64 = 512 * 1024 * 1024;
    /// Default ceiling on the converted document size: 1 GiB.
    pub const DEFAULT_MAX_OUTPUT_BYTES: u64 = 1024 * 1024 * 1024;
    /// Default ceiling on recorded findings.
    pub const DEFAULT_MAX_FINDINGS: usize = 10_000;
    /// Default aggregate XML attribute budget used by the OPC auditor: the
    /// auditor's ceiling, so a worksheet the reader accepts can be written.
    pub const DEFAULT_MAX_XML_ATTRIBUTES: usize = 1_000_000;

    /// The default ceilings.
    #[must_use]
    pub const fn new() -> Self {
        Self {
            max_input_bytes: Self::DEFAULT_MAX_INPUT_BYTES,
            max_output_bytes: Self::DEFAULT_MAX_OUTPUT_BYTES,
            max_findings: Self::DEFAULT_MAX_FINDINGS,
            max_xml_attributes: Self::DEFAULT_MAX_XML_ATTRIBUTES,
        }
    }

    /// Sets [`Self::max_input_bytes`].
    #[must_use]
    pub const fn max_input_bytes(mut self, bytes: u64) -> Self {
        self.max_input_bytes = bytes;
        self
    }

    /// Sets [`Self::max_output_bytes`].
    #[must_use]
    pub const fn max_output_bytes(mut self, bytes: u64) -> Self {
        self.max_output_bytes = bytes;
        self
    }

    /// Sets [`Self::max_findings`].
    #[must_use]
    pub const fn max_findings(mut self, findings: usize) -> Self {
        self.max_findings = findings;
        self
    }

    /// Sets the aggregate attribute budget for generated XML. XLSX
    /// accepts at most 1,000,000 attributes per part, its default here.
    /// Requesting a higher XLSX budget returns an invalid-limit write error.
    /// ODS uses the smaller of this budget and 1,000,000, returning
    /// [`Error::LimitExceeded`](crate::Error::LimitExceeded) with
    /// [`LimitKind::XmlAttributes`](crate::LimitKind::XmlAttributes) on overflow.
    #[must_use]
    pub const fn max_xml_attributes(mut self, attributes: usize) -> Self {
        self.max_xml_attributes = attributes;
        self
    }
}

impl Default for Limits {
    fn default() -> Self {
        Self::new()
    }
}

/// Finite ceilings applied when a converter reopens its generated package.
///
/// The three dimensions are shared by OLE and OPC readers. Format crates
/// retain their other parser ceilings at their standard defaults while these
/// common byte ceilings are forwarded to the leaf open options.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub struct ReopenLimits {
    /// Maximum complete source package size, in bytes.
    pub max_input_bytes: u64,
    /// Maximum declared size of one OLE stream or ZIP member, in bytes.
    pub max_entry_bytes: u64,
    /// Maximum aggregate declared stream or member size, in bytes.
    pub max_aggregate_bytes: u64,
}

impl ReopenLimits {
    /// Default complete package ceiling: 512 MiB.
    pub const DEFAULT_MAX_INPUT_BYTES: u64 = 512 * 1024 * 1024;
    /// Default per-entry ceiling: 512 MiB.
    pub const DEFAULT_MAX_ENTRY_BYTES: u64 = 512 * 1024 * 1024;
    /// Default aggregate entry ceiling: 2 GiB.
    pub const DEFAULT_MAX_AGGREGATE_BYTES: u64 = 2 * 1024 * 1024 * 1024;

    /// The standard finite reopen ceilings.
    #[must_use]
    pub const fn new() -> Self {
        Self {
            max_input_bytes: Self::DEFAULT_MAX_INPUT_BYTES,
            max_entry_bytes: Self::DEFAULT_MAX_ENTRY_BYTES,
            max_aggregate_bytes: Self::DEFAULT_MAX_AGGREGATE_BYTES,
        }
    }

    /// Sets the complete package ceiling.
    #[must_use]
    pub const fn max_input_bytes(mut self, bytes: u64) -> Self {
        self.max_input_bytes = bytes;
        self
    }

    /// Sets the per-entry ceiling.
    #[must_use]
    pub const fn max_entry_bytes(mut self, bytes: u64) -> Self {
        self.max_entry_bytes = bytes;
        self
    }

    /// Sets the aggregate entry ceiling.
    #[must_use]
    pub const fn max_aggregate_bytes(mut self, bytes: u64) -> Self {
        self.max_aggregate_bytes = bytes;
        self
    }
}

impl Default for ReopenLimits {
    fn default() -> Self {
        Self::new()
    }
}

/// Options of a conversion.
///
/// Each field has a consuming setter of the same name.
///
/// ```
/// use litchi_convert::{ImagePolicy, Limits, OnLoss, Options};
///
/// let options = Options::new()
///     .on_loss(OnLoss::Fail)
///     .images(ImagePolicy::Drop)
///     .limits(Limits::new().max_input_bytes(64 * 1024 * 1024));
/// assert_eq!(options.on_loss, OnLoss::Fail);
/// ```
#[derive(Debug, Clone)]
#[non_exhaustive]
pub struct Options {
    /// Explicitly convert an Excel 4.0/5.0/95 source to an editable BIFF8 XLS.
    /// Path exports require a new destination when this option is set.
    pub upgrade_biff8: bool,
    /// Select XLSM output when converting to SpreadsheetML, preserving XLS VBA projects.
    pub(crate) xlsm: bool,
    /// The loss policy.
    pub on_loss: OnLoss,
    /// Check the generated output for fidelity losses. Enabled by default.
    /// With the check disabled, losses visible only in the output can go unreported.
    /// For DOC to DOCX, disabling it also skips the read-back that can reject
    /// unreadable generated DOCX content. Native writer validation and the
    /// PPT shape check run in both modes.
    pub verify_output: bool,
    /// The policy for pictures the target cannot hold.
    pub images: ImagePolicy,
    /// The conversion ceilings.
    pub limits: Limits,
    /// The ceilings used when a family converter reopens a generated package.
    pub reopen_limits: ReopenLimits,
    /// The ceilings for decoding and rendering one picture.
    #[cfg(feature = "images")]
    pub image_limits: litchi_imgconv::Limits,
    /// The ceilings for translating one equation.
    #[cfg(feature = "equations")]
    pub equation_limits: litchi_equation::Limits,
    /// A shared budget the conversion charges its input and output bytes to,
    /// in addition to [`Self::limits`].
    pub budget: Option<Budget>,
    /// The bounds on the external-link records an XLS source (or an XLS
    /// output reopened for verification) may keep; the reader's defaults
    /// unless the caller raised them when it opened the source.
    #[cfg(feature = "sheet")]
    pub xls_external_link_limits: litchi_xls::ExternalLinkLimits,
}

impl Default for Options {
    fn default() -> Self {
        Self {
            upgrade_biff8: false,
            xlsm: false,
            on_loss: OnLoss::default(),
            verify_output: true,
            images: ImagePolicy::default(),
            limits: Limits::default(),
            reopen_limits: ReopenLimits::default(),
            #[cfg(feature = "images")]
            image_limits: litchi_imgconv::Limits::default(),
            #[cfg(feature = "equations")]
            equation_limits: litchi_equation::Limits::default(),
            budget: None,
            #[cfg(feature = "sheet")]
            xls_external_link_limits: litchi_xls::ExternalLinkLimits::default(),
        }
    }
}

impl Options {
    /// Default options enable output verification, record fidelity losses,
    /// transcode pictures to PNG and apply the standard resource ceilings.
    #[must_use]
    pub fn new() -> Self {
        Self::default()
    }

    /// Selects the explicit BIFF4/5 to BIFF8 XLS upgrade.
    #[must_use]
    pub fn upgrade_biff8(mut self, upgrade: bool) -> Self {
        self.upgrade_biff8 = upgrade;
        self
    }

    /// Selects macro-enabled SpreadsheetML for in-memory XLSX output.
    /// A path export selects the variant from its destination extension.
    #[must_use]
    pub fn xlsm(mut self, enabled: bool) -> Self {
        self.xlsm = enabled;
        self
    }

    /// Sets [`Self::on_loss`].
    #[must_use]
    pub fn on_loss(mut self, on_loss: OnLoss) -> Self {
        self.on_loss = on_loss;
        self
    }

    /// Controls the converter's output fidelity check. The source reader and
    /// writer still enforce their limits and report representability losses.
    /// For DOC to DOCX, `false` also skips the read-back that can reject unreadable output.
    #[must_use]
    pub fn verify_output(mut self, verify: bool) -> Self {
        self.verify_output = verify;
        self
    }

    /// Sets [`Self::images`].
    #[must_use]
    pub fn images(mut self, images: ImagePolicy) -> Self {
        self.images = images;
        self
    }

    /// Sets [`Self::limits`].
    #[must_use]
    pub fn limits(mut self, limits: Limits) -> Self {
        self.limits = limits;
        self
    }

    /// Sets [`Self::reopen_limits`].
    #[must_use]
    pub fn reopen_limits(mut self, limits: ReopenLimits) -> Self {
        self.reopen_limits = limits;
        self
    }

    /// Sets [`Self::image_limits`].
    #[cfg(feature = "images")]
    #[must_use]
    pub fn image_limits(mut self, limits: litchi_imgconv::Limits) -> Self {
        self.image_limits = limits;
        self
    }

    /// Sets [`Self::equation_limits`].
    #[cfg(feature = "equations")]
    #[must_use]
    pub fn equation_limits(mut self, limits: litchi_equation::Limits) -> Self {
        self.equation_limits = limits;
        self
    }

    /// Sets [`Self::xls_external_link_limits`].
    #[cfg(feature = "sheet")]
    #[must_use]
    pub fn xls_external_link_limits(mut self, limits: litchi_xls::ExternalLinkLimits) -> Self {
        self.xls_external_link_limits = limits;
        self
    }

    /// Sets [`Self::budget`].
    #[must_use]
    pub fn budget(mut self, budget: Budget) -> Self {
        self.budget = Some(budget);
        self
    }
}
