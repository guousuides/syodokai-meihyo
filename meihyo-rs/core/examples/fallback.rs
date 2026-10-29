//! 追加フォントの確認用: `cargo run -p meihyo-core --example fallback -- フォント 出力.pdf`
use std::sync::Arc;

fn main() {
    let args: Vec<String> = std::env::args().collect();
    let bytes = std::fs::read(&args[1]).unwrap();
    let info = meihyo_core::inspect(&bytes).unwrap();
    println!("{} / {:?} / covers 𠮷: {:?}", info.name, info.unsupported, meihyo_core::covers(&bytes, &['𠮷', '髙', '﨑']));
    meihyo_core::set_fallbacks(vec![meihyo_core::FontFile { name: info.name, bytes: Arc::new(bytes) }]).unwrap();
    let csv = "氏名,ふりがな,作品形式,作品名（創作）,釈文（創作）,創作の種類\n柺川𠮷男,よしかわ,創作,春𠮷,𠮷野家,自由\n";
    let sheet = meihyo_core::Sheet::parse(csv.as_bytes()).unwrap();
    let pdf = meihyo_core::individual_pdf(&sheet.entry(0), &Default::default()).unwrap();
    std::fs::write(&args[2], pdf).unwrap();
}
