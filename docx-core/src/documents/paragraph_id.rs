#[cfg(not(test))]
thread_local! {
    static PARA_ID: std::cell::Cell<usize> = const { std::cell::Cell::new(1) };
}

#[cfg(not(test))]
pub fn generate_para_id() -> String {
    let id = PARA_ID.with(|para_id| {
        let id = para_id.get();
        para_id.set(id + 1);
        id
    });
    format!("{:08x}", id)
}

#[cfg(not(test))]
pub fn reset_para_id() {
    PARA_ID.with(|para_id| para_id.set(1));
}

#[cfg(test)]
pub fn generate_para_id() -> String {
    "12345678".to_owned()
}

#[cfg(test)]
pub fn reset_para_id() {
    // NOP
}
