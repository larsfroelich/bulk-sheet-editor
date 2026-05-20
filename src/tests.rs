use crate::ui_step_modules::column_label_from_index;
use calamine::{Data, DataType, Range};

#[test]
fn test_mapping_bug() {
    // Create a range that doesn't start at A1
    // It starts at B3 (2, 1) and ends at C4 (3, 2)
    let mut range: Range<Data> = Range::new((2, 1), (3, 2));
    range.set_value((2, 1), Data::String("B3 value".to_string()));
    range.set_value((3, 2), Data::String("C4 value".to_string()));

    let (start_row, start_col) = range.start().unwrap_or((0, 0));
    let mut mapped_cells = std::collections::HashMap::new();
    for (row, col, value) in range.cells() {
        if value.is_empty() {
            continue;
        }
        // This is the fixed logic
        let label = format!(
            "{}{}",
            column_label_from_index(start_col + col as u32),
            start_row + row as u32 + 1
        );
        mapped_cells.insert(label, value.to_string());
    }

    println!("Mapped cells: {:?}", mapped_cells);

    assert!(mapped_cells.contains_key("B3"), "Should contain B3");
    assert!(mapped_cells.contains_key("C4"), "Should contain C4");
    assert_eq!(mapped_cells.get("B3").unwrap(), "B3 value");
    assert_eq!(mapped_cells.get("C4").unwrap(), "C4 value");
}

#[test]
fn test_xml_escaping() {
    use quick_xml::Writer;
    use quick_xml::events::{BytesStart, Event};

    let mut writer = Writer::new(Vec::new());
    let value = "A & B < C > D";

    let mut cell = BytesStart::new("c");
    cell.push_attribute(("r", "A1"));
    writer.write_event(Event::Start(cell)).unwrap();
    writer
        .write_event(Event::Text(quick_xml::events::BytesText::new(value)))
        .unwrap();
    writer
        .write_event(Event::End(quick_xml::events::BytesEnd::new("c")))
        .unwrap();

    let result = String::from_utf8(writer.into_inner()).unwrap();
    println!("XML Result: {}", result);
    assert!(result.contains("A &amp; B &lt; C &gt; D"));
}
