pub mod client;
pub mod config;
pub mod error;

#[cfg(feature = "mcp")]
pub mod server;

pub use client::SharePointClient;
pub use config::{AuthMode, Config, TokenProvider};
pub use error::{SpError, SpResult};
