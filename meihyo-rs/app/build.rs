// Windows の exe にアイコンを埋め込む
fn main() {
    if std::env::var("CARGO_CFG_TARGET_OS").as_deref() == Ok("windows") {
        let mut res = winresource::WindowsResource::new();
        res.set_icon("assets/icon.ico");
        res.compile().expect("アイコンの埋め込みに失敗しました");
    }
}
