//! Comprehensive PPTX Writer Showcase
//!
//! This example creates a full-featured PowerPoint presentation demonstrating
//! all writer capabilities. The output file can be opened in Microsoft PowerPoint,
//! LibreOffice Impress, or Google Slides to visually verify all features.
//!
//! ## Output File
//!
//! Creates `pptx_writer_showcase.pptx` with 15+ slides demonstrating:
//! - All background types (solid, linear gradient, radial gradient, patterns)
//! - All transition types (20+ different transitions)
//! - Shape creation (text boxes, rectangles, ellipses)
//! - Speaker notes
//! - Slide manipulation (add, duplicate, move)
//! - Custom slide sizing (widescreen 16:9)
//!
//! ## Usage
//!
//! ```bash
//! cargo run -p litchi --example pptx_writer_showcase --features pptx
//! ```
//!
//! Then open `pptx_writer_showcase.pptx` in PowerPoint to verify!

use litchi_pptx::transition::{
    Axis, InOut, Kind, Ms, Shape as TransitionShape, Side, Speed, Spokes, Transition,
};
use litchi_pptx::{BackgroundColor, GradientStop, PatternType, SlideBackground};
use std::error::Error;

fn background_color(value: &str) -> BackgroundColor {
    BackgroundColor::parse(value).expect("example background color")
}

fn main() -> Result<(), Box<dyn Error>> {
    println!("======================================================");
    println!("  PPTX Writer Showcase - Creating Presentation");
    println!("======================================================\n");

    // Create a new presentation package
    let mut builder = litchi_pptx::builder::Builder::new()?;

    let slide_count = {
        let pres = builder.presentation()?;

        // Set widescreen dimensions (16:9)
        println!("✓ Setting widescreen slide size (16:9)");
        pres.set_widescreen_slide_size();

        // Create slides demonstrating all features
        create_title_slide(pres)?;
        create_solid_background_slides(pres)?;
        create_gradient_slides(pres)?;
        create_pattern_slides(pres)?;
        create_shape_demos(pres)?;
        create_transition_showcase(pres)?;
        create_notes_demo(pres)?;
        create_summary_slide(pres)?;

        // Test slide manipulation
        println!("✓ Testing slide duplication");
        let last_idx = pres.slide_count() - 1;
        let dup_idx = pres.duplicate_slide(last_idx)?;
        pres.slide_mut(dup_idx)
            .unwrap()
            .set_title("Duplicate Slide (Moved)");

        println!("✓ Testing slide reordering");
        pres.move_slide(dup_idx, 1)?; // Move duplicate to position 2

        pres.slide_count()
    };

    // Save the presentation
    let output_path = "pptx_writer_showcase.pptx";
    println!("\n✓ Saving presentation to: {}", output_path);
    let pkg = builder.build()?;
    pkg.save(output_path)?;

    println!("\n======================================================");
    println!(
        "  SUCCESS! Presentation created with {} slides",
        slide_count
    );
    println!("======================================================");
    println!(
        "\nOpen '{}' in PowerPoint to verify all features!",
        output_path
    );
    println!("\nFeatures demonstrated:");
    println!("  ✓ Solid backgrounds (4 colors)");
    println!("  ✓ Linear gradients (multiple color stops)");
    println!("  ✓ Radial gradients");
    println!("  ✓ Pattern fills (6 different patterns)");
    println!("  ✓ Transitions (15+ types)");
    println!("  ✓ Shapes (text boxes, rectangles, ellipses)");
    println!("  ✓ Speaker notes");
    println!("  ✓ Slide manipulation (duplicate, move)");

    Ok(())
}

/// Slide 1: Title slide with fade transition
fn create_title_slide(pres: &mut litchi_pptx::builder::Presentation) -> Result<(), Box<dyn Error>> {
    println!("✓ Creating slide 1: Title slide");

    let slide = pres.add_slide()?;
    slide.set_title("PPTX Writer Feature Showcase");

    // Dark blue background
    slide.set_background(SlideBackground::solid(background_color("1F4E78")));

    // Add subtitle
    slide.add_text_box(
        "Demonstrating All Writer Capabilities",
        914400,  // 1" from left
        2743200, // 3" from top
        7315200, // 8" wide
        914400,  // 1" tall
    );

    // Fade transition
    slide.set_transition(
        Transition::new(Kind::Fade { black: None })
            .with_speed(Speed::Medium)
            .with_after(Ms::new(1000)?),
    );

    slide.set_notes("Welcome slide demonstrating title, background, and fade transition.");

    Ok(())
}

/// Slides 2-5: Solid backgrounds in different colors
fn create_solid_background_slides(
    pres: &mut litchi_pptx::builder::Presentation,
) -> Result<(), Box<dyn Error>> {
    println!("✓ Creating slides 2-5: Solid backgrounds");

    let colors = vec![
        ("4472C4", "Professional Blue", Kind::Push(Side::Left)),
        ("ED7D31", "Warm Orange", Kind::Push(Side::Right)),
        ("70AD47", "Fresh Green", Kind::Push(Side::Up)),
        ("FFC000", "Bright Yellow", Kind::Push(Side::Down)),
    ];

    for (color, name, transition) in colors {
        let slide = pres.add_slide()?;
        slide.set_title(&format!("Solid Background: {}", name));
        slide.set_background(SlideBackground::solid(background_color(color)));

        slide.add_text_box(
            &format!("Background Color: #{}", color),
            914400,
            2743200,
            7315200,
            914400,
        );

        slide.set_transition(Transition::new(transition).with_speed(Speed::Fast));

        slide.set_notes(&format!("Solid {} background with push transition.", name));
    }

    Ok(())
}

/// Slides 6-7: Gradient backgrounds
fn create_gradient_slides(
    pres: &mut litchi_pptx::builder::Presentation,
) -> Result<(), Box<dyn Error>> {
    println!("✓ Creating slides 6-7: Gradient backgrounds");

    // Linear gradient (3 colors)
    let slide = pres.add_slide()?;
    slide.set_title("Linear Gradient Background");

    let linear_gradient = SlideBackground::linear_gradient(
        90.0, // Vertical gradient
        vec![
            GradientStop::new(0.0, background_color("4472C4")).unwrap(), // Blue
            GradientStop::new(0.5, background_color("70AD47")).unwrap(), // Green
            GradientStop::new(1.0, background_color("FFC000")).unwrap(), // Yellow
        ],
    )?;
    slide.set_background(linear_gradient);

    slide.add_text_box(
        "Three-color linear gradient: Blue → Green → Yellow",
        914400,
        2743200,
        7315200,
        914400,
    );

    slide.set_transition(Transition::new(Kind::Wipe(Side::Left)).with_speed(Speed::Medium));

    slide.set_notes("Linear gradient with three color stops at 0%, 50%, and 100%.");

    // Radial gradient (2 colors)
    let slide = pres.add_slide()?;
    slide.set_title("Radial Gradient Background");

    let radial_gradient = SlideBackground::radial_gradient(vec![
        GradientStop::new(0.0, background_color("FFFFFF")).unwrap(), // White center
        GradientStop::new(1.0, background_color("000000")).unwrap(), // Black edges
    ]);
    slide.set_background(radial_gradient);

    slide.add_text_box(
        "Radial gradient: White center to black edges",
        914400,
        2743200,
        7315200,
        914400,
    );

    slide.set_transition(
        Transition::new(Kind::Split {
            axis: Axis::Horizontal,
            toward: None,
        })
        .with_speed(Speed::Medium),
    );

    slide.set_notes("Radial gradient radiating from center outward.");

    Ok(())
}

/// Slides 8-13: Pattern backgrounds
fn create_pattern_slides(
    pres: &mut litchi_pptx::builder::Presentation,
) -> Result<(), Box<dyn Error>> {
    println!("✓ Creating slides 8-13: Pattern backgrounds");

    let patterns = vec![
        (
            PatternType::DiagonalCross,
            "Diagonal Cross",
            "FF0000",
            "FFFF00",
            Kind::Shape(TransitionShape::Circle),
        ),
        (
            PatternType::Cross,
            "Cross",
            "0000FF",
            "FFFFFF",
            Kind::Shape(TransitionShape::Diamond),
        ),
        (
            PatternType::Horizontal,
            "Horizontal Lines",
            "00FF00",
            "000000",
            Kind::Shape(TransitionShape::Plus),
        ),
        (
            PatternType::Vertical,
            "Vertical Lines",
            "FF00FF",
            "FFFFFF",
            Kind::Wedge,
        ),
        (
            PatternType::SmallGrid,
            "Small Grid",
            "000000",
            "E0E0E0",
            Kind::Dissolve,
        ),
        (
            PatternType::LargeCheck,
            "Large Checkerboard",
            "FF0000",
            "000000",
            Kind::Random,
        ),
    ];

    for (pattern, name, fg, bg, transition) in patterns {
        let slide = pres.add_slide()?;
        slide.set_title(&format!("Pattern: {}", name));

        slide.set_background(SlideBackground::pattern(
            pattern,
            background_color(fg),
            background_color(bg),
        ));

        slide.add_text_box(
            &format!("Foreground: #{}, Background: #{}", fg, bg),
            914400,
            2743200,
            7315200,
            914400,
        );

        slide.set_transition(Transition::new(transition).with_speed(Speed::Slow));

        slide.set_notes(&format!(
            "{} pattern with custom foreground and background colors.",
            name
        ));
    }

    Ok(())
}

/// Slides 14-15: Shape demonstrations
fn create_shape_demos(pres: &mut litchi_pptx::builder::Presentation) -> Result<(), Box<dyn Error>> {
    println!("✓ Creating slides 14-15: Shape demonstrations");

    // Slide with rectangles and ellipses
    let slide = pres.add_slide()?;
    slide.set_title("Shapes: Rectangles and Ellipses");
    slide.set_background(SlideBackground::solid(background_color("F5F5F5")));

    // Add red rectangle
    slide.add_rectangle(
        914400,                     // 1" from left
        1828800,                    // 2" from top
        2286000,                    // 2.5" wide
        1371600,                    // 1.5" tall
        Some("FF0000".to_string()), // Red
    );
    slide.add_text_box("Red Rectangle", 914400, 1828800, 2286000, 1371600);

    // Add blue ellipse
    slide.add_ellipse(
        3657600,                    // 4" from left
        1828800,                    // 2" from top
        2286000,                    // 2.5" wide
        1371600,                    // 1.5" tall
        Some("0000FF".to_string()), // Blue
    );
    slide.add_text_box("Blue Ellipse", 3657600, 1828800, 2286000, 1371600);

    // Add green rectangle
    slide.add_rectangle(
        6400800,                    // 7" from left
        1828800,                    // 2" from top
        1828800,                    // 2" wide
        1371600,                    // 1.5" tall
        Some("00FF00".to_string()), // Green
    );
    slide.add_text_box("Green Box", 6400800, 1828800, 1828800, 1371600);

    slide.set_transition(Transition::new(Kind::Blinds(Axis::Horizontal)).with_speed(Speed::Fast));

    slide.set_notes("Demonstrates rectangles and ellipses with different colors.");

    // Slide with multiple text boxes
    let slide = pres.add_slide()?;
    slide.set_title("Multiple Text Boxes");
    slide.set_background(SlideBackground::solid(background_color("FFFFFF")));

    let texts = vec![
        ("Large Title Text", 914400, 1828800, 7315200, 914400),
        ("Smaller body text", 914400, 2743200, 3657600, 685800),
        ("Right-aligned text", 4572000, 2743200, 3657600, 685800),
        ("Footer text", 914400, 4572000, 7315200, 457200),
    ];

    for (text, x, y, w, h) in texts {
        slide.add_text_box(text, x, y, w, h);
    }

    slide
        .set_transition(Transition::new(Kind::Checker(Axis::Horizontal)).with_speed(Speed::Medium));

    slide.set_notes("Multiple text boxes at different positions and sizes.");

    Ok(())
}

/// Slides 16-18: Transition showcase
fn create_transition_showcase(
    pres: &mut litchi_pptx::builder::Presentation,
) -> Result<(), Box<dyn Error>> {
    println!("✓ Creating slides 16-18: Transition showcase");

    // Zoom transition
    let slide = pres.add_slide()?;
    slide.set_title("Zoom In Transition");
    slide.set_background(SlideBackground::solid(background_color("E7E6E6")));
    slide.add_text_box("This slide zooms in", 914400, 2743200, 7315200, 914400);
    slide.set_transition(Transition::new(Kind::Zoom(InOut::In)).with_speed(Speed::Medium));

    // Wheel transition
    let slide = pres.add_slide()?;
    slide.set_title("Wheel Transition (8 spokes)");
    slide.set_background(SlideBackground::solid(background_color("FFE699")));
    slide.add_text_box("Watch the wheel spin!", 914400, 2743200, 7315200, 914400);
    slide.set_transition(
        Transition::new(Kind::Wheel(Spokes::Eight))
            .with_speed(Speed::Medium)
            .with_click(true),
    );

    // Shape transition
    let slide = pres.add_slide()?;
    slide.set_title("Shape Transition (Circle)");
    slide.set_background(SlideBackground::solid(background_color("C6E0B4")));
    slide.add_text_box("Circle reveal animation", 914400, 2743200, 7315200, 914400);
    slide.set_transition(
        Transition::new(Kind::Shape(TransitionShape::Circle)).with_speed(Speed::Slow),
    );

    Ok(())
}

/// Slide 19: Speaker notes demonstration
fn create_notes_demo(pres: &mut litchi_pptx::builder::Presentation) -> Result<(), Box<dyn Error>> {
    println!("✓ Creating slide 19: Speaker notes");

    let slide = pres.add_slide()?;
    slide.set_title("Speaker Notes Demonstration");
    slide.set_background(SlideBackground::solid(background_color("D5E8D4")));

    slide.add_text_box(
        "This slide has comprehensive speaker notes.",
        914400,
        2743200,
        7315200,
        914400,
    );

    slide.add_text_box(
        "Check the notes section in PowerPoint!",
        914400,
        3657600,
        7315200,
        685800,
    );

    slide.set_transition(Transition::new(Kind::Fade { black: None }).with_speed(Speed::Medium));

    slide.set_notes(
        "This is a detailed speaker note demonstrating the notes feature.\n\n\
        Key points to mention:\n\
        1. Speaker notes are fully supported\n\
        2. Notes can contain multiple paragraphs\n\
        3. They appear in Presenter View\n\
        4. Very useful for presentations\n\n\
        Remember to emphasize the comprehensive nature of the PPTX writer!",
    );

    Ok(())
}

/// Slide 20: Summary
fn create_summary_slide(
    pres: &mut litchi_pptx::builder::Presentation,
) -> Result<(), Box<dyn Error>> {
    println!("✓ Creating slide 20: Summary");

    let slide = pres.add_slide()?;
    slide.set_title("Feature Summary");
    slide.set_background(SlideBackground::solid(background_color("1F4E78")));

    let features = vec![
        ("✓ Solid Backgrounds", 914400, 1828800),
        ("✓ Linear Gradients", 914400, 2286000),
        ("✓ Radial Gradients", 914400, 2743200),
        ("✓ Pattern Fills", 914400, 3200400),
        ("✓ 15+ Transitions", 914400, 3657600),
        ("✓ Shapes (Text, Rect, Ellipse)", 914400, 4114800),
        ("✓ Speaker Notes", 914400, 4572000),
        ("✓ Slide Manipulation", 914400, 5029200),
    ];

    for (text, x, y) in features {
        slide.add_text_box(text, x, y, 7315200, 457200);
    }

    slide.set_transition(Transition::new(Kind::Fade { black: None }).with_speed(Speed::Medium));

    slide.set_notes("Summary of all features demonstrated in this presentation.");

    Ok(())
}
