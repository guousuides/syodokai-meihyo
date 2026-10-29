//! 動作確認用: `cargo run -p meihyo-core --example gen -- 入力.csv 出力ディレクトリ`
fn main() {
    let args: Vec<String> = std::env::args().collect();
    let entries = meihyo_core::parse_csv(&std::fs::read(&args[1]).unwrap()).unwrap();
    let out = std::path::Path::new(&args[2]);
    std::fs::create_dir_all(out).unwrap();
    std::fs::write(out.join("combined.pdf"), meihyo_core::combined_pdf(&entries).unwrap()).unwrap();
    for e in &entries {
        std::fs::write(out.join(e.file_name()), meihyo_core::individual_pdf(e).unwrap()).unwrap();
    }
    std::fs::write(out.join("preview.svg"), meihyo_core::preview_svg(&entries[0])).unwrap();
    println!("{} 件", entries.len());
}
