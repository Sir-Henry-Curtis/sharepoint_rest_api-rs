pub mod builder;
pub mod client;
pub mod config;
pub mod error;
pub mod model;

#[cfg(feature = "mcp")]
pub mod server;

pub use builder::ListQueryBuilder;
pub use client::SharePointClient;
pub use config::{AuthMode, Config, TokenProvider};
pub use error::{SpError, SpResult};
pub use model::{SpFile, SpGroup, SpList, SpListItem, SpRoleAssignment, SpRoleDefinition, SpUser, SpWeb};
