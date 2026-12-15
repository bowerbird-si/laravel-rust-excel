#![no_main]

use laravel_rust_excel_fuzz::parse_xlsx;
use libfuzzer_sys::fuzz_target;

fuzz_target!(|data: &[u8]| {
    parse_xlsx(data);
});
