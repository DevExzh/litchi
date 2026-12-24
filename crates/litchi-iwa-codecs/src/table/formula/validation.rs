use super::{
    DecodeError, DecodeLimit, DecodeOptions, FormulaWriteAxisReference, FormulaWriteCellReference,
    FormulaWriteContext, FormulaWriteNode, FormulaWriteOwnerUid, FormulaWriteRequirements,
    InvalidReason, MAX_DEPTH, ResolvedFormulaWriteOwner, checked, malformed,
};

/// Whether the native function defers this zero-based argument.
/// IF, IFS and CHOOSE evaluate the selector first and delimit each
/// remaining argument. IFERROR, AND and OR use ordinary postfix nodes.
#[must_use]
pub const fn is_deferred_argument(function: u32, index: usize) -> bool {
    index != 0 && matches!(function, 19 | 62 | 313)
}

// Each branch starts with an empty value stack. An operator inside the
// branch must never consume the selector or a previous argument.
// Use bounded storage even for arbitrary caller-provided postfix input.
pub(super) struct ThunkStack {
    frames: [(usize, u32); 64],
    pub(super) depth: usize,
    pub(super) pending: u32,
}

impl ThunkStack {
    pub(super) const fn new() -> Self {
        Self {
            frames: [(0, 0); 64],
            depth: 0,
            pending: 0,
        }
    }

    fn begin(&mut self, stack: &mut usize) -> Result<(), DecodeError> {
        if *stack == 0 {
            return Err(DecodeError::invalid(InvalidReason::InvalidPostfix));
        }
        let maximum = self.frames.len();
        let frame = self.frames.get_mut(self.depth).ok_or_else(|| {
            DecodeError::limited(DecodeLimit::Nesting {
                observed: u32::try_from(self.depth + 1).unwrap_or(u32::MAX),
                maximum: u32::try_from(maximum).unwrap_or(u32::MAX),
            })
        })?;
        *frame = (*stack, self.pending);
        self.depth += 1;
        *stack = 0;
        self.pending = 0;
        Ok(())
    }

    fn end(&mut self, stack: &mut usize) -> Result<(), DecodeError> {
        if self.depth == 0 || *stack != 1 || self.pending != 0 {
            return Err(DecodeError::invalid(InvalidReason::InvalidPostfix));
        }
        self.depth -= 1;
        let (outer, pending) = self.frames[self.depth];
        *stack = checked(outer, 1)?;
        self.pending = pending.checked_add(1).ok_or_else(malformed)?;
        Ok(())
    }

    fn consume(&mut self, identifier: u32, count: u32) -> Result<(), DecodeError> {
        if self.pending == 0 {
            return Ok(());
        }
        if count.checked_sub(1) != Some(self.pending)
            || !is_deferred_argument(identifier, 1)
            || (identifier == 62 && count > 3)
            || (identifier == 313 && !count.is_multiple_of(2))
        {
            return Err(DecodeError::invalid(InvalidReason::InvalidPostfix));
        }
        self.pending = 0;
        Ok(())
    }
}

pub(super) fn validate_write_node(
    node: &FormulaWriteNode<'_>,
    stack: &mut usize,
    thunks: &mut ThunkStack,
    context: Option<FormulaWriteContext>,
    owners: &[ResolvedFormulaWriteOwner],
) -> Result<(), DecodeError> {
    match node {
        FormulaWriteNode::BeginThunk => return thunks.begin(stack),
        FormulaWriteNode::EndThunk => return thunks.end(stack),
        FormulaWriteNode::Function {
            identifier,
            argument_count,
        } => {
            thunks.consume(*identifier, *argument_count)?;
            if *identifier == 0 {
                return Err(DecodeError::invalid(InvalidReason::InvalidScalar));
            }
            let arguments = usize::try_from(*argument_count).map_err(|_error| malformed())?;
            if *stack < arguments {
                return Err(DecodeError::invalid(InvalidReason::InvalidPostfix));
            }
            *stack = checked(*stack - arguments, 1)?;
        },
        _ if thunks.pending != 0 => {
            return Err(DecodeError::invalid(InvalidReason::InvalidPostfix));
        },
        FormulaWriteNode::Number(value) => {
            if !value.is_finite() || (value.is_sign_negative() && *value != 0.0) {
                return Err(DecodeError::invalid(InvalidReason::InvalidScalar));
            }
            *stack = checked(*stack, 1)?;
        },
        FormulaWriteNode::Text(text) => {
            if text.contains('\0') {
                return Err(DecodeError::invalid(InvalidReason::InvalidScalar));
            }
            *stack = checked(*stack, 1)?;
        },
        FormulaWriteNode::Boolean(_) | FormulaWriteNode::CellReference { .. } => {
            *stack = checked(*stack, 1)?;
        },
        FormulaWriteNode::CategoryReference(reference) => {
            if reference.internal_owner == 0 {
                return Err(DecodeError::invalid(InvalidReason::ExternalOwner));
            }
            *stack = checked(*stack, 1)?;
        },
        FormulaWriteNode::ResolvedCellReference { owner, reference } => {
            let target = resolved_target(context, owners, *owner)?;
            validate_cell_endpoint(*reference, target)?;
            *stack = checked(*stack, 1)?;
        },
        FormulaWriteNode::ResolvedRange { owner, start, end } => {
            let target = resolved_target(context, owners, *owner)?;
            validate_cell_endpoint(*start, target)?;
            validate_cell_endpoint(*end, target)?;
            validate_endpoint_order(*start, *end)?;
            *stack = checked(*stack, 1)?;
        },
        FormulaWriteNode::WholeRows { owner, start, end } => {
            let target = resolved_target(context, owners, *owner)?;
            validate_axis_endpoint(*start, target.rows)?;
            validate_axis_endpoint(*end, target.rows)?;
            validate_axis_order(*start, *end)?;
            *stack = checked(*stack, 1)?;
        },
        FormulaWriteNode::WholeColumns { owner, start, end } => {
            let target = resolved_target(context, owners, *owner)?;
            validate_axis_endpoint(*start, target.columns)?;
            validate_axis_endpoint(*end, target.columns)?;
            validate_axis_order(*start, *end)?;
            *stack = checked(*stack, 1)?;
        },
        FormulaWriteNode::Binary(_) | FormulaWriteNode::Range => {
            if *stack < 2 {
                return Err(DecodeError::invalid(InvalidReason::InvalidPostfix));
            }
            *stack -= 1;
        },
        FormulaWriteNode::Negation | FormulaWriteNode::Percent => {
            if *stack == 0 {
                return Err(DecodeError::invalid(InvalidReason::InvalidPostfix));
            }
        },
    }
    Ok(())
}

#[derive(Clone, Copy)]
pub(super) struct WriteTarget {
    pub(super) internal_owner: u32,
    pub(super) uid: Option<FormulaWriteOwnerUid>,
    pub(super) rows: u32,
    pub(super) columns: u32,
}

pub(super) fn validate_write_context(
    context: Option<FormulaWriteContext>,
    owners: &[ResolvedFormulaWriteOwner],
) -> Result<(), DecodeError> {
    let Some(context) = context else {
        if owners.is_empty() {
            return Ok(());
        }
        return Err(DecodeError::invalid(InvalidReason::ExternalOwner));
    };
    if context.internal_owner == 0
        || context.rows == 0
        || context.columns == 0
        || context.host_row >= context.rows
        || context.host_column >= context.columns
    {
        return Err(DecodeError::invalid(InvalidReason::InvalidCoordinate));
    }
    let mut previous = None;
    for owner in owners {
        if owner.internal_owner == 0
            || owner.internal_owner == context.internal_owner
            || owner.rows == 0
            || owner.columns == 0
            || owner.uid == FormulaWriteOwnerUid::from_halves(0, 0)
            || previous.is_some_and(|uid| uid >= owner.uid)
        {
            return Err(DecodeError::invalid(InvalidReason::ExternalOwner));
        }
        previous = Some(owner.uid);
    }
    for (index, owner) in owners.iter().enumerate() {
        if owners[index + 1..]
            .iter()
            .any(|candidate| candidate.internal_owner == owner.internal_owner)
        {
            return Err(DecodeError::invalid(InvalidReason::ExternalOwner));
        }
    }
    Ok(())
}

pub(super) fn resolved_target(
    context: Option<FormulaWriteContext>,
    owners: &[ResolvedFormulaWriteOwner],
    uid: Option<FormulaWriteOwnerUid>,
) -> Result<WriteTarget, DecodeError> {
    let context = context.ok_or_else(|| DecodeError::invalid(InvalidReason::ExternalOwner))?;
    match uid {
        None => Ok(WriteTarget {
            internal_owner: context.internal_owner,
            uid: None,
            rows: context.rows,
            columns: context.columns,
        }),
        Some(uid) => {
            let position = owners
                .binary_search_by_key(&uid, |owner| owner.uid)
                .map_err(|_error| DecodeError::invalid(InvalidReason::ExternalOwner))?;
            let owner = owners[position];
            Ok(WriteTarget {
                internal_owner: owner.internal_owner,
                uid: Some(uid),
                rows: owner.rows,
                columns: owner.columns,
            })
        },
    }
}

pub(super) fn validate_cell_endpoint(
    reference: FormulaWriteCellReference,
    target: WriteTarget,
) -> Result<(), DecodeError> {
    if reference.row >= target.rows || reference.column >= target.columns {
        Err(DecodeError::invalid(InvalidReason::InvalidCoordinate))
    } else {
        Ok(())
    }
}

fn validate_axis_endpoint(
    reference: FormulaWriteAxisReference,
    maximum: u32,
) -> Result<(), DecodeError> {
    if reference.index >= maximum {
        Err(DecodeError::invalid(InvalidReason::InvalidCoordinate))
    } else {
        Ok(())
    }
}

fn validate_endpoint_order(
    start: FormulaWriteCellReference,
    end: FormulaWriteCellReference,
) -> Result<(), DecodeError> {
    if start.row > end.row || start.column > end.column {
        Err(DecodeError::invalid(InvalidReason::InvalidCoordinate))
    } else {
        Ok(())
    }
}

fn validate_axis_order(
    start: FormulaWriteAxisReference,
    end: FormulaWriteAxisReference,
) -> Result<(), DecodeError> {
    if start.index > end.index {
        Err(DecodeError::invalid(InvalidReason::InvalidCoordinate))
    } else {
        Ok(())
    }
}

pub(super) fn validate_owner_entries(
    observed: usize,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    if observed > options.max_owner_entries {
        return Err(DecodeError::limited(DecodeLimit::Owners {
            observed,
            maximum: options.max_owner_entries,
        }));
    }
    Ok(())
}

pub(super) fn validate_write_requirements(
    requirements: FormulaWriteRequirements,
    options: DecodeOptions,
) -> Result<(), DecodeError> {
    let buffa_max = usize::try_from(buffa::MAX_MESSAGE_BYTES).map_err(|_error| malformed())?;
    if requirements.output_bytes > options.max_bytes || requirements.output_bytes > buffa_max {
        return Err(DecodeError::limited(DecodeLimit::Bytes {
            observed: requirements.output_bytes,
            maximum: options.max_bytes.min(buffa_max),
        }));
    }
    if requirements.fields > options.max_fields {
        return Err(DecodeError::limited(DecodeLimit::Fields {
            observed: requirements.fields,
            maximum: options.max_fields,
        }));
    }
    if requirements.work_bytes > options.max_work {
        return Err(DecodeError::limited(DecodeLimit::Work {
            observed: requirements.work_bytes,
            maximum: options.max_work,
        }));
    }
    if requirements.nodes > options.max_nodes {
        return Err(DecodeError::limited(DecodeLimit::Nodes {
            observed: requirements.nodes,
            maximum: options.max_nodes,
        }));
    }
    if requirements.text_bytes > options.max_text_bytes {
        return Err(DecodeError::limited(DecodeLimit::Text {
            observed: requirements.text_bytes,
            maximum: options.max_text_bytes,
        }));
    }
    if options.recursion_limit == 0
        || options.recursion_limit > MAX_DEPTH
        || requirements.max_depth > options.recursion_limit
    {
        return Err(DecodeError::limited(DecodeLimit::Nesting {
            observed: requirements.max_depth.max(options.recursion_limit),
            maximum: options.recursion_limit.min(MAX_DEPTH),
        }));
    }
    Ok(())
}
