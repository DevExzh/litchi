//! Generate Buffa messages with the public IWA schema's inline required
//! messages, optional values and open i32 enum fields. The stock generator
//! boxes singular messages and can omit a default required submessage.
//! The bounded, raw-preserving projections are generated separately.

use std::{
    collections::BTreeMap,
    env,
    error::Error,
    fs,
    path::{Path, PathBuf},
    process::Command,
};

use buffa::Message;
use buffa_descriptor::generated::descriptor::{
    DescriptorProto, EnumDescriptorProto, FieldDescriptorProto as Field, FileDescriptorSet,
    field_descriptor_proto::{Label, Type},
};
use heck::{ToSnakeCase, ToUpperCamelCase};
use proc_macro2::{Ident, TokenStream};
use quote::{format_ident, quote};

pub(super) fn generate(root: &Path, files: &[PathBuf]) -> Result<(), Box<dyn Error>> {
    let out = PathBuf::from(env::var_os("OUT_DIR").ok_or("missing OUT_DIR")?);
    let path = out.join("iwa.bin");
    println!("cargo:rerun-if-env-changed=PROTOC");
    let status = Command::new(env::var_os("PROTOC").unwrap_or_else(|| "protoc".into()))
        .arg("-I")
        .arg(root)
        .arg("-o")
        .arg(&path)
        .args(files)
        .status()?;
    if !status.success() {
        return Err(format!("protoc failed for the IWA schemas ({status})").into());
    }
    let set = FileDescriptorSet::decode_from_slice(&fs::read(path)?)?;
    let mut messages = Messages::new();
    for file in &set.file {
        let prefix = format!(".{}", file.package.as_deref().expect("package name"));
        index(&mut messages, &prefix, &file.message_type);
    }
    let mut modules = BTreeMap::<_, TokenStream>::new();
    for file in &set.file {
        let package = file.package.as_deref().expect("IWA package name");
        let body = declarations(&file.message_type, &file.enum_type, &messages);
        let (parent, child) = package
            .split_once('.')
            .map_or((package, None), |(p, c)| (p, Some(c)));
        modules
            .entry(module(parent))
            .or_default()
            .extend(match child {
                Some(child) => {
                    let child = module(child);
                    quote!(pub mod #child { #body })
                },
                None => body,
            });
    }
    let source: TokenStream = modules
        .into_iter()
        .map(|(name, body)| quote!(pub mod #name { #body }))
        .collect();
    fs::write(
        out.join("iwa_protos.rs"),
        source.to_string().replace("} ", "}\n"),
    )?;
    Ok(())
}

fn module(name: &str) -> Ident {
    format_ident!("{}", name.to_snake_case())
}

fn type_name(name: &str) -> Ident {
    format_ident!("{}", name.to_upper_camel_case())
}

fn path(name: &str) -> TokenStream {
    let (prefix, name) = name
        .trim_start_matches('.')
        .rsplit_once('.')
        .expect("qualified type");
    let parts = prefix.split('.').map(module);
    let name = type_name(name);
    quote!(crate::generated::#(#parts::)*#name)
}

fn declarations(
    messages: &[DescriptorProto],
    enums: &[EnumDescriptorProto],
    index: &Messages<'_>,
) -> TokenStream {
    let mut tokens = TokenStream::new();
    for descriptor in messages {
        let name = descriptor.name.as_deref().expect("message name");
        tokens.extend(message(name, &descriptor.field, index));
        if !descriptor.nested_type.is_empty() || !descriptor.enum_type.is_empty() {
            let module = module(name);
            let nested = declarations(&descriptor.nested_type, &descriptor.enum_type, index);
            tokens.extend(quote!(pub mod #module { #nested }));
        }
    }
    for descriptor in enums {
        tokens.extend(enumeration(descriptor));
    }
    tokens
}

fn variant(name: &Ident, value: &str) -> Ident {
    let value = value.to_upper_camel_case();
    let short = value
        .strip_prefix(&name.to_string())
        .filter(|s| s.starts_with(char::is_uppercase))
        .unwrap_or(&value);
    format_ident!("{short}")
}

fn enumeration(descriptor: &EnumDescriptorProto) -> TokenStream {
    let name = type_name(descriptor.name.as_deref().expect("enum name"));
    let names: Vec<_> = descriptor
        .value
        .iter()
        .map(|item| item.name.as_deref().expect("enum value"))
        .collect();
    let variants: Vec<_> = names.iter().map(|v| variant(&name, v)).collect();
    let numbers: Vec<_> = descriptor
        .value
        .iter()
        .map(|v| v.number.expect("enum number"))
        .collect();
    let first = &variants[0];
    quote! {
        #[derive(Clone, Copy, Debug, PartialEq, Eq, Hash, PartialOrd, Ord)]
        #[repr(i32)]
        pub enum #name { #(#variants = #numbers,)* }
        impl #name {
            pub const fn is_valid(n: i32) -> bool { matches!(n, #(#numbers)|*) }
            #[deprecated(note = "Use TryFrom<i32> instead")]
            pub fn from_i32(n: i32) -> Option<Self> { Self::try_from(n).ok() }
            pub fn as_str_name(&self) -> &'static str { match self { #(Self::#variants => #names,)* } }
            pub fn from_str_name(s: &str) -> Option<Self> { match s { #(#names => Some(Self::#variants),)* _ => None } }
        }
        impl Default for #name { fn default() -> Self { Self::#first } }
        impl From<#name> for i32 { fn from(v: #name) -> i32 { v as i32 } }
        impl TryFrom<i32> for #name {
            type Error = crate::UnknownEnumValue;
            fn try_from(n: i32) -> Result<Self, crate::UnknownEnumValue> {
                match n { #(#numbers => Ok(Self::#variants),)* _ => Err(crate::UnknownEnumValue(n)) }
            }
        }
        impl ::buffa::Enumeration for #name {
            fn from_i32(n: i32) -> Option<Self> { Self::from_i32(n) }
            fn to_i32(&self) -> i32 { *self as i32 }
            fn proto_name(&self) -> &'static str { self.as_str_name() }
            fn from_proto_name(s: &str) -> Option<Self> { Self::from_str_name(s) }
            fn values() -> &'static [Self] { &[#(Self::#variants,)*] }
        }
    }
}

#[derive(Default)]
struct Body {
    fields: BTreeMap<usize, TokenStream>,
    defaults: TokenStream,
    accessors: TokenStream,
    size: TokenStream,
    write: TokenStream,
    merge: TokenStream,
}

fn message(name: &str, fields: &[Field], messages: &Messages<'_>) -> TokenStream {
    let mut body = Body::default();
    // Keep both passes of the encoder in tag order.
    let mut sorted = fields.iter().enumerate().collect::<Vec<_>>();
    sorted.sort_by_key(|(_, f)| f.number);
    for (index, field) in sorted {
        body.field(name, index, field);
    }
    let copy = derives(name, fields, messages, true).then(|| quote!(Copy,));
    let eq = derives(name, fields, messages, false).then(|| quote!(Eq, Hash,));
    let name = type_name(name);
    let Body {
        fields,
        defaults,
        accessors,
        size,
        write,
        merge,
    } = body;
    let fields = fields.into_values();
    quote! {
        #[derive(Clone, Debug, PartialEq, #copy #eq)]
        pub struct #name { #(#fields)* }
        impl Default for #name { fn default() -> Self { Self { #defaults } } }
        impl #name { #accessors }
        ::buffa::impl_default_instance!(#name);
        impl ::buffa::Message for #name {
            fn compute_size(&self, cache: &mut ::buffa::SizeCache) -> u32 {
                let mut size = 0u64;
                #size
                ::buffa::saturate_size(size)
            }
            fn write_to(&self, cache: &mut ::buffa::SizeCache, buf: &mut impl ::buffa::EncodeSink) {
                #write
            }
            fn merge_field(&mut self, tag: ::buffa::encoding::Tag, buf: &mut impl ::buffa::bytes::Buf, ctx: ::buffa::DecodeContext<'_>) -> Result<(), ::buffa::DecodeError> {
                match tag.field_number() {
                    #merge
                    _ => ::buffa::encoding::skip_field_depth(tag, buf, ctx.depth())?,
                }
                Ok(())
            }
            fn clear(&mut self) { *self = Self::default(); }
        }
    }
}

type Messages<'a> = BTreeMap<String, &'a DescriptorProto>;

fn index<'a>(map: &mut Messages<'a>, prefix: &str, descriptors: &'a [DescriptorProto]) {
    for descriptor in descriptors {
        let key = format!(
            "{prefix}.{}",
            descriptor.name.as_deref().expect("message name")
        );
        index(map, &key, &descriptor.nested_type);
        map.insert(key, descriptor);
    }
}

// The only recursive singular edges in the native schemas.
fn boxed(parent: &str, field: &Field) -> bool {
    matches!(
        (parent, field.type_name.as_deref()),
        (
            "ChartSelectionPathArchive",
            Some(".TSCH.ChartSelectionPathArchive")
        ) | ("FormatStructArchive", Some(".TSK.CustomFormatArchive"))
            | ("CustomFormatArchive", Some(".TSK.FormatStructArchive"))
    )
}

fn derives(parent: &str, fields: &[Field], messages: &Messages<'_>, copy: bool) -> bool {
    fields.iter().all(|f| {
        let repeated = f.label == Some(Label::Repeated);
        if copy && repeated {
            return false;
        }
        match f.r#type.expect("field type") {
            Type::Message => {
                let target = messages[f.type_name.as_ref().expect("field type name")];
                !repeated
                    && !boxed(parent, f)
                    && derives(
                        target.name.as_deref().expect("name"),
                        &target.field,
                        messages,
                        copy,
                    )
            },
            Type::Float | Type::Double => copy,
            Type::String | Type::Bytes => !copy,
            _ => true,
        }
    })
}

impl Body {
    fn field(&mut self, parent: &str, index: usize, f: &Field) {
        let raw = f.name.as_deref().expect("field name").to_snake_case();
        let id = buffa_codegen::idents::make_field_ident(&raw);
        let tag = u32::try_from(f.number.expect("field tag")).expect("non-negative tag");
        let kind = f.r#type.expect("field type");
        let label = f.label.expect("field label");
        let (ty, codec, wire) = match kind {
            Type::Bool => (quote!(bool), "bool", "Varint"),
            Type::Int32 | Type::Enum => (quote!(i32), "int32", "Varint"),
            Type::Sint32 => (quote!(i32), "sint32", "Varint"),
            Type::Int64 => (quote!(i64), "int64", "Varint"),
            Type::Uint32 => (quote!(u32), "uint32", "Varint"),
            Type::Uint64 => (quote!(u64), "uint64", "Varint"),
            Type::Float => (quote!(f32), "float", "Fixed32"),
            Type::Double => (quote!(f64), "double", "Fixed64"),
            Type::Fixed32 => (quote!(u32), "fixed32", "Fixed32"),
            Type::Fixed64 => (quote!(u64), "fixed64", "Fixed64"),
            Type::String => (quote!(String), "string", "LengthDelimited"),
            Type::Bytes => (quote!(Vec<u8>), "bytes", "LengthDelimited"),
            Type::Message => (
                path(f.type_name.as_deref().expect("message field")),
                "message",
                "LengthDelimited",
            ),
            _ => panic!("unsupported IWA field type {kind:?}"),
        };
        let inner = if boxed(parent, f) {
            quote!(Box<#ty>)
        } else {
            ty.clone()
        };
        let stored = match label {
            Label::Optional => quote!(Option<#inner>),
            Label::Repeated => quote!(Vec<#inner>),
            Label::Required => inner,
        };
        let deprecated = (f.options.deprecated == Some(true)).then(|| quote!(#[deprecated]));
        self.fields
            .insert(index, quote!(#deprecated pub #id: #stored,));
        let default = self.accessors(f, &id, &ty);
        self.defaults.extend(quote!(#id: #default,));

        let tag_len = buffa::encoding::varint_len(u64::from(tag) << 3) as u64;
        let scope = |op: TokenStream| match label {
            Label::Required => quote!({let value = &self.#id; #op}),
            Label::Optional => quote!(if let Some(value) = &self.#id { #op }),
            Label::Repeated => quote!(for value in &self.#id { #op }),
        };
        let mut merge = TokenStream::new();
        if kind == Type::Message {
            self.size.extend(scope(quote! {
                let slot = cache.reserve();
                let len = value.compute_size(cache);
                cache.set(slot, len);
                size += #tag_len + ::buffa::encoding::varint_len(len as u64) as u64 + len as u64;
            }));
            self.write.extend(scope(quote! {
                ::buffa::types::put_len_delimited_header(#tag, cache.consume_next() as u64, buf);
                value.write_to(cache,buf);
            }));
            merge.extend(match label {
                Label::Optional => {
                    quote!(self.#id.get_or_insert_default().merge_length_delimited(buf,ctx)?;)
                },
                Label::Required => quote!(self.#id.merge_length_delimited(buf,ctx)?;),
                Label::Repeated => quote! {
                    ctx.register_element_memory(::core::mem::size_of::<#ty>())?;
                    let mut value = #ty::default();
                    value.merge_length_delimited(buf,ctx)?;
                    self.#id.push(value);
                },
            });
        } else {
            let decode = format_ident!("decode_{codec}");
            let encode = format_ident!("encode_{codec}");
            let len = format_ident!("{codec}_encoded_len");
            let value = if wire == "LengthDelimited" {
                quote!(value)
            } else {
                quote!(*value)
            };
            let size = match wire {
                "Fixed32" => quote!(4u64),
                "Fixed64" => quote!(8u64),
                _ if kind == Type::Bool => quote!(1u64),
                _ => quote!(::buffa::types::#len(#value) as u64),
            };
            let wt = format_ident!("{wire}");
            if f.options.packed == Some(true) {
                let payload = quote!(let len: u64 = self.#id.iter().map(|value| #size).sum(););
                self.size.extend(quote!(if !self.#id.is_empty() {
                    #payload
                    size += #tag_len + ::buffa::encoding::varint_len(len) as u64 + len;
                }));
                self.write.extend(quote!(if !self.#id.is_empty() {
                    #payload
                    ::buffa::types::put_len_delimited_header(#tag,len,buf);
                    for value in &self.#id { ::buffa::types::#encode(#value,buf); }
                }));
            } else {
                self.size.extend(scope(quote!(size += #tag_len + #size;)));
                self.write.extend(scope(quote! {
                    ::buffa::encoding::Tag::new(#tag, ::buffa::encoding::WireType::#wt).encode(buf);
                    ::buffa::types::#encode(#value,buf);
                }));
            }
            let decoded = quote!(::buffa::types::#decode(buf)?);
            merge.extend(match label {
                Label::Required => quote!(self.#id = #decoded;),
                Label::Optional => quote!(self.#id = Some(#decoded);),
                Label::Repeated if wire == "LengthDelimited" => quote! {
                    ctx.register_element_memory(::core::mem::size_of::<#ty>())?;
                    self.#id.push(#decoded);
                },
                Label::Repeated => quote!(self.#id.push(#decoded);),
            });
            if label == Label::Repeated && wire != "LengthDelimited" {
                self.merge.extend(quote! {
                    #tag if tag.wire_type() == ::buffa::encoding::WireType::LengthDelimited => {
                        use ::buffa::bytes::Buf as _;
                        let length = usize::try_from(::buffa::encoding::decode_varint(buf)?)
                            .map_err(|_| ::buffa::DecodeError::MessageTooLarge)?;
                        if buf.remaining() < length { return Err(::buffa::DecodeError::UnexpectedEof); }
                        let mut packed = buf.take(length);
                        while packed.has_remaining() { self.#id.push(::buffa::types::#decode(&mut packed)?); }
                    }
                });
            }
        }
        let wt = format_ident!("{wire}");
        self.merge.extend(quote! {
            #tag => {
                ::buffa::encoding::check_wire_type(tag, ::buffa::encoding::WireType::#wt)?;
                #merge
            }
        });
    }

    fn accessors(&mut self, field: &Field, id: &Ident, ty: &TokenStream) -> TokenStream {
        let label = field.label.expect("label");
        let kind = field.r#type.expect("type");
        let default = field.default_value.as_deref();
        if kind == Type::Enum {
            let full = field.type_name.as_deref().expect("enum field");
            let ty = path(full);
            let default = match default {
                None => quote!(#ty::default()),
                Some(value) => {
                    let variant =
                        variant(&type_name(full.rsplit('.').next().expect("name")), value);
                    quote!(#ty::#variant)
                },
            };
            let set = format_ident!("set_{}", id);
            let push = format_ident!("push_{}", id);
            self.accessors.extend(match label {
                Label::Optional => quote! {
                    pub fn #id(&self) -> #ty { self.#id.and_then(#ty::from_i32).unwrap_or(#default) }
                    pub fn #set(&mut self, v:#ty) { self.#id=Some(v as i32); }
                },
                Label::Required => quote! {
                    pub fn #id(&self) -> #ty { #ty::from_i32(self.#id).unwrap_or(#default) }
                    pub fn #set(&mut self,v:#ty) { self.#id=v as i32; }
                },
                Label::Repeated => quote! {
                    pub fn #id(&self) -> std::iter::FilterMap<std::iter::Cloned<std::slice::Iter<'_,i32>>, fn(i32)->Option<#ty>> {
                        self.#id.iter().cloned().filter_map(#ty::from_i32)
                    }
                    pub fn #push(&mut self,v:#ty) { self.#id.push(v as i32); }
                }
            });
            if label == Label::Required {
                return quote!(#default as i32);
            }
        } else {
            let value = match (kind, default) {
                (_, None) => quote!(Default::default()),
                (Type::Float, Some(v)) => {
                    let v = v.parse::<f32>().expect("float");
                    quote!(#v)
                },
                (Type::Double, Some(v)) => {
                    let v = v.parse::<f64>().expect("double");
                    quote!(#v)
                },
                (_, Some(v)) => v.parse::<TokenStream>().expect("scalar default"),
            };
            if label == Label::Required {
                return value;
            }
            if label == Label::Optional && kind != Type::Message {
                self.accessors.extend(match kind {
                    Type::String => {
                        quote!(pub fn #id(&self)->&str {self.#id.as_deref().unwrap_or_default()})
                    },
                    Type::Bytes => {
                        quote!(pub fn #id(&self)->&[u8] {self.#id.as_deref().unwrap_or_default()})
                    },
                    _ => quote!(pub fn #id(&self)->#ty {self.#id.unwrap_or(#value)}),
                });
            }
        }
        quote!(Default::default())
    }
}
