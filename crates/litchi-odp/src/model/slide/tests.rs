use super::*;

#[test]
fn test_slide_new() {
    let slide = Slide {
        title: None,
        text: String::new(),
        index: 0,
        notes: None,
        transition: None,
        animations: vec![],
        legacy_animation: None,
        shapes: vec![],
    };
    assert!(slide.title.is_none());
    assert!(slide.text.is_empty());
}

#[test]
fn test_slide_with_content() {
    let slide = Slide {
        title: Some("Test Slide".to_string()),
        text: "Slide content".to_string(),
        index: 5,
        notes: Some("Speaker notes".to_string()),
        transition: None,
        animations: vec![],
        legacy_animation: None,
        shapes: vec![],
    };
    assert_eq!(slide.title().unwrap(), Some("Test Slide"));
    assert_eq!(slide.text().unwrap(), "Slide content");
    assert_eq!(slide.index(), 5);
    assert_eq!(slide.notes().unwrap(), Some("Speaker notes"));
}

#[test]
fn test_slide_title_method() {
    let slide = Slide {
        title: Some("Title".to_string()),
        text: String::new(),
        index: 0,
        notes: None,
        transition: None,
        animations: vec![],
        legacy_animation: None,
        shapes: vec![],
    };
    assert_eq!(slide.title().unwrap(), Some("Title"));
}

#[test]
fn test_slide_title_none() {
    let slide = Slide {
        title: None,
        text: String::new(),
        index: 0,
        notes: None,
        transition: None,
        animations: vec![],
        legacy_animation: None,
        shapes: vec![],
    };
    assert_eq!(slide.title().unwrap(), None);
}

#[test]
fn test_slide_text_method() {
    let slide = Slide {
        title: None,
        text: "Hello World".to_string(),
        index: 0,
        notes: None,
        transition: None,
        animations: vec![],
        legacy_animation: None,
        shapes: vec![],
    };
    assert_eq!(slide.text().unwrap(), "Hello World");
}

#[test]
fn test_slide_shapes_method() {
    let shapes = vec![Shape {
        shape_type: litchi_core::ShapeType::TextBox,
        text: "Shape 1".to_string(),
        name: Some("Shape1".to_string()),
        x: Some("0cm".to_string()),
        y: Some("0cm".to_string()),
        width: Some("5cm".to_string()),
        height: Some("3cm".to_string()),
        style_name: None,
        ..Shape::new()
    }];
    let slide = Slide {
        title: None,
        text: String::new(),
        index: 0,
        notes: None,
        transition: None,
        animations: vec![],
        legacy_animation: None,
        shapes,
    };
    assert_eq!(slide.shapes().unwrap().len(), 1);
}

#[test]
fn test_slide_index_method() {
    let slide = Slide {
        title: None,
        text: String::new(),
        index: 42,
        notes: None,
        transition: None,
        animations: vec![],
        legacy_animation: None,
        shapes: vec![],
    };
    assert_eq!(slide.index(), 42);
}

#[test]
fn test_slide_notes_method() {
    let slide = Slide {
        title: None,
        text: String::new(),
        index: 0,
        notes: Some("Notes".to_string()),
        transition: None,
        animations: vec![],
        legacy_animation: None,
        shapes: vec![],
    };
    assert_eq!(slide.notes().unwrap(), Some("Notes"));
}

#[test]
fn test_slide_notes_none() {
    let slide = Slide {
        title: None,
        text: String::new(),
        index: 0,
        notes: None,
        transition: None,
        animations: vec![],
        legacy_animation: None,
        shapes: vec![],
    };
    assert_eq!(slide.notes().unwrap(), None);
}

#[test]
fn test_slide_clone() {
    let slide = Slide {
        title: Some("Title".to_string()),
        text: "Content".to_string(),
        index: 1,
        notes: Some("Notes".to_string()),
        transition: None,
        animations: vec![],
        legacy_animation: None,
        shapes: vec![],
    };
    let cloned = slide.clone();
    assert_eq!(slide.title, cloned.title);
    assert_eq!(slide.text, cloned.text);
    assert_eq!(slide.index, cloned.index);
}

#[test]
fn test_shape_new() {
    let shape = Shape::new();
    assert_eq!(shape.shape_type, litchi_core::ShapeType::AutoShape);
    assert!(shape.text.is_empty());
    assert!(shape.name.is_none());
    assert!(shape.x.is_none());
    assert!(shape.y.is_none());
    assert!(shape.width.is_none());
    assert!(shape.height.is_none());
    assert!(shape.style_name.is_none());
}

#[test]
fn test_shape_default() {
    let shape: Shape = Default::default();
    assert_eq!(shape.shape_type, litchi_core::ShapeType::AutoShape);
    assert!(shape.text.is_empty());
}

#[test]
fn test_shape_text_method() {
    let shape = Shape {
        shape_type: litchi_core::ShapeType::TextBox,
        text: "Hello".to_string(),
        name: None,
        x: None,
        y: None,
        width: None,
        height: None,
        style_name: None,
        ..Shape::new()
    };
    assert_eq!(shape.text().unwrap(), "Hello");
}

#[test]
fn test_shape_shape_type_method() {
    let shape = Shape {
        shape_type: litchi_core::ShapeType::Picture,
        text: String::new(),
        name: None,
        x: None,
        y: None,
        width: None,
        height: None,
        style_name: None,
        ..Shape::new()
    };
    assert_eq!(shape.shape_type(), litchi_core::ShapeType::Picture);
}

#[test]
fn test_shape_has_text() {
    let mut shape = Shape::new();
    assert!(!shape.has_text());

    shape.text = "   ".to_string();
    assert!(!shape.has_text());

    shape.text = "Hello".to_string();
    assert!(shape.has_text());
}

#[test]
fn test_shape_name_method() {
    let shape = Shape {
        shape_type: litchi_core::ShapeType::TextBox,
        text: String::new(),
        name: Some("MyShape".to_string()),
        x: None,
        y: None,
        width: None,
        height: None,
        style_name: None,
        ..Shape::new()
    };
    assert_eq!(shape.name(), Some("MyShape"));
}

#[test]
fn test_shape_name_none() {
    let shape = Shape {
        shape_type: litchi_core::ShapeType::TextBox,
        text: String::new(),
        name: None,
        x: None,
        y: None,
        width: None,
        height: None,
        style_name: None,
        ..Shape::new()
    };
    assert_eq!(shape.name(), None);
}

#[test]
fn test_shape_position() {
    let shape = Shape {
        shape_type: litchi_core::ShapeType::TextBox,
        text: String::new(),
        name: None,
        x: Some("10cm".to_string()),
        y: Some("5cm".to_string()),
        width: None,
        height: None,
        style_name: None,
        ..Shape::new()
    };
    let (x, y) = shape.position();
    assert_eq!(x, Some("10cm"));
    assert_eq!(y, Some("5cm"));
}

#[test]
fn test_shape_dimensions() {
    let shape = Shape {
        shape_type: litchi_core::ShapeType::TextBox,
        text: String::new(),
        name: None,
        x: None,
        y: None,
        width: Some("20cm".to_string()),
        height: Some("15cm".to_string()),
        style_name: None,
        ..Shape::new()
    };
    let (w, h) = shape.dimensions();
    assert_eq!(w, Some("20cm"));
    assert_eq!(h, Some("15cm"));
}

#[test]
fn test_shape_clone() {
    let shape = Shape {
        shape_type: litchi_core::ShapeType::Placeholder,
        text: "Content".to_string(),
        name: Some("Shape1".to_string()),
        x: Some("1cm".to_string()),
        y: Some("2cm".to_string()),
        width: Some("10cm".to_string()),
        height: Some("5cm".to_string()),
        style_name: Some("Style1".to_string()),
        ..Shape::new()
    };
    let cloned = shape.clone();
    assert_eq!(shape.shape_type, cloned.shape_type);
    assert_eq!(shape.text, cloned.text);
    assert_eq!(shape.name, cloned.name);
}

#[test]
fn test_shape_debug() {
    let shape = Shape::new();
    let debug_str = format!("{shape:?}");
    assert!(debug_str.contains("Shape"));
}
