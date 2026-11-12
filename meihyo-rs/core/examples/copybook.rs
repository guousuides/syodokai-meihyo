//! 法帖コピーの PDF を作る: cargo run -p meihyo-core --example copybook -- 回答.csv 出力.pdf
use meihyo_core::{combined_pdf, Adjustments, CardKind, Sheet};

fn main() {
    let args: Vec<String> = std::env::args().collect();
    let csv = std::path::PathBuf::from(&args[1]);
    let mut sheet = Sheet::parse(&std::fs::read(&csv).unwrap()).unwrap();
    sheet.base_dir = csv.parent().map(|p| p.to_path_buf());
    sheet.set_kind(CardKind::Copybook);
    let entries = sheet.entries();
    for e in &entries {
        println!("{} / {:?} / {:?}", e.department_year, e.image, meihyo_core::review(e, &Default::default()).iter().map(|i| &i.message).collect::<Vec<_>>());
    }
    std::fs::write(&args[2], combined_pdf(&entries, &Adjustments::default()).unwrap()).unwrap();
}
