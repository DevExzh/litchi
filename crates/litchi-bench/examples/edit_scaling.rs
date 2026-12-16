//! Run the edit_scaling.py workload as consecutive immutable File operations.

use litchi::{NewNode, batch};

fn main() -> Result<(), Box<dyn std::error::Error>> {
    let mut args = std::env::args_os().skip(1);
    let input = args.next().ok_or("missing document")?;
    let commands = std::fs::read(args.next().ok_or("missing commands")?)?;
    let output = args.next().ok_or("missing output")?;
    let items = batch::from_bytes(&commands, &batch::SourceLimits::default())?;
    let mut file = litchi::open(input)?;
    for item in items {
        let path = item.path.as_deref();
        file = match item.command.as_str() {
            "set" => file.set(
                path.ok_or("missing path")?,
                item.props.ok_or("missing props")?,
            )?,
            "add" => {
                let node = NewNode::wire(item.kind.ok_or("missing kind")?)
                    .with_props(item.props.ok_or("missing props")?)?;
                file.add(item.parent.as_deref().ok_or("missing parent")?, node)?
                    .file
            },
            "remove" => file.remove(path.ok_or("missing path")?)?,
            _ => return Err("unknown command".into()),
        };
    }
    file.save_as(output)?;
    Ok(())
}
