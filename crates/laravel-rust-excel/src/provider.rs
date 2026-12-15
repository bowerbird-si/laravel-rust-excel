use laravel::config::{Config, Env};
use laravel::container::{Container, Registrar};
use laravel::foundation::ServiceProvider;

use crate::{ExcelConfig, FastExcel};

/// The Rust equivalent of PHP FastExcel's `fastexcel` container binding.
///
/// Use [`make`](Self::make) for an independent builder with the application defaults.
#[derive(Clone)]
pub struct ExcelFactory(FastExcel);

impl ExcelFactory {
    /// Creates a configured FastExcel builder, like resolving PHP's `fastexcel` binding.
    pub fn make(&self) -> FastExcel {
        self.0.clone()
    }
}

/// Registers [`ExcelConfig`], [`ExcelFactory`], and [`FastExcel`], like PHP's
/// `Rap2hpoutre\FastExcel\Providers\FastExcelServiceProvider`.
///
/// ```
/// use laravel::Application;
/// use laravel_rust_excel::FastExcelServiceProvider;
///
/// let _builder = Application::configure().with_providers(|providers| {
///     providers.add(FastExcelServiceProvider::new());
/// });
/// ```
#[derive(Debug, Clone, Copy, Default)]
#[non_exhaustive]
pub struct FastExcelServiceProvider;

impl FastExcelServiceProvider {
    /// Creates the Laravel service provider, like PHP's `FastExcelServiceProvider`.
    pub const fn new() -> Self {
        Self
    }
}

impl ServiceProvider for FastExcelServiceProvider {
    fn config(&self, config: &mut Config, env: &Env) {
        config.discover(env!("CARGO_CRATE_NAME"), env);
    }

    fn register(&self, app: &mut Registrar) {
        app.singleton(|app: Container| async move {
            FastExcel::from_config(app.config().section::<ExcelConfig>())
                .map(ExcelFactory)
                .map_err(|error| laravel::abort_with(500, error.to_string()))
        });
        app.bind(|app: Container| async move { Ok(app.resolve::<ExcelFactory>().await?.make()) });
    }

    async fn boot(&self, app: &Container) -> laravel::Result<()> {
        app.resolve::<ExcelFactory>().await?;
        Ok(())
    }
}
