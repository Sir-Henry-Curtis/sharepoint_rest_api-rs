pub mod builder;
pub mod client;
pub mod config;
pub mod device_code;
pub mod error;
pub mod model;
pub mod odata_validator;

#[cfg(feature = "mcp")]
pub mod server;

pub use builder::ListQueryBuilder;
pub use client::SharePointClient;
pub use config::{AuthMode, Config, TokenProvider};
pub use device_code::{begin_device_code_flow, poll_device_code_token, DeviceCodeFlow};
pub use error::{SpError, SpResult};
pub use model::{SpFile, SpGroup, SpList, SpListItem, SpRoleAssignment, SpRoleDefinition, SpUser, SpWeb};
