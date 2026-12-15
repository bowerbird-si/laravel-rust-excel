//! Export an XLSX file and read it back with application-configured FastExcel defaults.

use laravel::Application;
use laravel_rust_excel::{Cell, ExcelFactory, FastExcelServiceProvider, RowInput};

#[tokio::main(flavor = "current_thread")]
async fn main() -> Result<(), Box<dyn std::error::Error>> {
    let directory = tempfile::tempdir()?;
    let app = Application::configure()
        .for_testing(directory.path())
        .with_providers(|providers| {
            providers.add(FastExcelServiceProvider::new());
        })
        .try_create()?;
    let excel = app.resolve::<ExcelFactory>().await.make();

    let path = excel.export(
        directory.path().join("orders.xlsx"),
        [RowInput::named([
            ("Order", Cell::from_string("A001", false)),
            ("Product", Cell::from_string("Notebook", false)),
        ])],
    )?;
    for row in excel.import(path)? {
        for (column, value) in row.iter() {
            println!("{column} = {value}");
        }
    }

    Ok(())
}
