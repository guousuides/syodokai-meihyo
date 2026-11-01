//! 新入生の名票の確認用: `cargo run -p meihyo-core --example freshman -- 入力.csv 出力.pdf`
fn main() {
    let args: Vec<String> = std::env::args().collect();
    let mut sheet = meihyo_core::Sheet::parse(&std::fs::read(&args[1]).unwrap()).unwrap();
    sheet.set_kind(meihyo_core::CardKind::Freshman);
    let entries = sheet.entries();
    for e in &entries {
        for issue in meihyo_core::review(e, &Default::default()) {
            println!("{}: [{}] {}", e.name, issue.column, issue.message);
        }
    }
    let pdf = meihyo_core::combined_pdf(&entries, &meihyo_core::Adjustments::default()).unwrap();
    std::fs::write(&args[2], pdf).unwrap();
    println!("{} 件", entries.len());
}
