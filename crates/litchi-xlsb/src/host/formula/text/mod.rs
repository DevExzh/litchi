//! XLSB formula-text compiler facade.

mod ast;
mod builder_context;
mod builtin;
mod classes;
mod codec;
mod compiler;
mod model;
mod parser;
mod references;
mod rpn;
mod validation;

pub use builder_context::BuilderContext;
pub use compiler::Compiler;
pub(crate) use model::CompilationContext;
pub(crate) use validation::{FORMULA_ERRORS, excel_name_eq};

#[cfg(test)]
pub(super) use builtin::has_builtin_function;

#[cfg(test)]
mod tests;
