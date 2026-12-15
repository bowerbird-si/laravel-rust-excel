#![no_main]

use laravel_rust_excel_fuzz::parse_csv;
use libfuzzer_sys::fuzz_target;

fuzz_target!(|data: &[u8]| {
    parse_csv(data);
});
