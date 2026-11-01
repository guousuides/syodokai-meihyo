//! 動作確認用: `cargo run -p meihyo-core --example gen -- 入力.csv 出力ディレクトリ`
fn main() {
    let args: Vec<String> = std::env::args().collect();
    let sheet = meihyo_core::Sheet::parse(&std::fs::read(&args[1]).unwrap()).unwrap();
    let entries = sheet.entries();
    let adj = meihyo_core::Adjustments::default();
    let out = std::path::Path::new(&args[2]);
    std::fs::create_dir_all(out).unwrap();
    std::fs::write(out.join("combined.pdf"), meihyo_core::combined_pdf(&entries, &adj).unwrap()).unwrap();
    for e in &entries {
        std::fs::write(out.join(e.file_name()), meihyo_core::individual_pdf(e, &adj).unwrap()).unwrap();
        for issue in meihyo_core::review(e, &Default::default()) {
            println!("{}: [{}] {}", e.name, issue.column, issue.message);
        }
    }
    println!("{} 件", entries.len());
}
