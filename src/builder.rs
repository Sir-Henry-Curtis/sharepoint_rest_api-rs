use serde_json::Value;

use crate::client::{items::ItemQuery, SharePointClient};
use crate::error::SpResult;

/// Fluent OData query builder for SharePoint list items.
///
/// Obtain an instance via [`SharePointClient::list_query`] and chain method calls
/// to compose the query, then call [`execute`](Self::execute) for a single page or
/// [`execute_all`](Self::execute_all) to automatically follow `__next` pagination
/// until all items are fetched.
///
/// # Example
///
/// ```no_run
/// # async fn run() -> Result<(), Box<dyn std::error::Error>> {
/// # let client = sharepoint_mcp::SharePointClient::new(sharepoint_mcp::Config::from_env()?)?;
/// // Single page
/// let tasks = client
///     .list_query("Tasks")
///     .filter("Status eq 'Active'")
///     .select("ID,Title,Status,DueDate")
///     .orderby("DueDate asc")
///     .top(100)
///     .execute()
///     .await?;
///
/// // All pages — follows __next links automatically
/// let all_tasks = client
///     .list_query("Tasks")
///     .filter("Status eq 'Active'")
///     .execute_all()
///     .await?;
/// # Ok(()) }
/// ```
pub struct ListQueryBuilder<'a> {
    client: &'a SharePointClient,
    list_title: String,
    filter: Option<String>,
    select: Option<String>,
    expand: Option<String>,
    orderby: Option<String>,
    top: Option<u32>,
    skip: Option<u32>,
}

impl<'a> ListQueryBuilder<'a> {
    pub(crate) fn new(client: &'a SharePointClient, list_title: impl Into<String>) -> Self {
        Self {
            client,
            list_title: list_title.into(),
            filter: None,
            select: None,
            expand: None,
            orderby: None,
            top: None,
            skip: None,
        }
    }

    /// OData `$filter` expression, e.g. `"Status eq 'Active'"`.
    pub fn filter(mut self, f: impl Into<String>) -> Self {
        self.filter = Some(f.into());
        self
    }

    /// Comma-separated field names to include, e.g. `"ID,Title,Modified"`.
    pub fn select(mut self, s: impl Into<String>) -> Self {
        self.select = Some(s.into());
        self
    }

    /// Comma-separated relationships to expand, e.g. `"File,Author"`.
    pub fn expand(mut self, e: impl Into<String>) -> Self {
        self.expand = Some(e.into());
        self
    }

    /// OData `$orderby` expression, e.g. `"Modified desc"`.
    pub fn orderby(mut self, o: impl Into<String>) -> Self {
        self.orderby = Some(o.into());
        self
    }

    /// Maximum items per request. Also used as the page size by [`execute_all`](Self::execute_all).
    pub fn top(mut self, n: u32) -> Self {
        self.top = Some(n);
        self
    }

    /// Number of items to skip (manual pagination). Ignored by [`execute_all`](Self::execute_all).
    pub fn skip(mut self, n: u32) -> Self {
        self.skip = Some(n);
        self
    }

    /// Execute the query and return a single page of results.
    pub async fn execute(self) -> SpResult<Vec<Value>> {
        let ListQueryBuilder { client, list_title, filter, select, expand, orderby, top, skip } = self;
        client
            .get_items(
                &list_title,
                ItemQuery {
                    filter: filter.as_deref(),
                    select: select.as_deref(),
                    expand: expand.as_deref(),
                    orderby: orderby.as_deref(),
                    top,
                    skip,
                    skiptoken: None,
                },
            )
            .await
    }

    /// Execute the query following all `__next` pagination links until all items are fetched.
    ///
    /// The `top` value sets the page size (defaults to 5 000 if not specified).
    /// `skip` is ignored because server-side paging uses opaque continuation tokens.
    pub async fn execute_all(self) -> SpResult<Vec<Value>> {
        let ListQueryBuilder { client, list_title, filter, select, expand, orderby, top, .. } = self;
        client
            .get_all_items(
                &list_title,
                ItemQuery {
                    filter: filter.as_deref(),
                    select: select.as_deref(),
                    expand: expand.as_deref(),
                    orderby: orderby.as_deref(),
                    top: top.or(Some(5000)),
                    skip: None,
                    skiptoken: None,
                },
            )
            .await
    }
}

impl SharePointClient {
    /// Start a fluent OData query for items in `list_title`.
    ///
    /// # Example
    ///
    /// ```no_run
    /// # async fn run() -> Result<(), Box<dyn std::error::Error>> {
    /// # let client = sharepoint_mcp::SharePointClient::new(sharepoint_mcp::Config::from_env()?)?;
    /// let items = client
    ///     .list_query("Tasks")
    ///     .filter("Priority eq 'High'")
    ///     .select("ID,Title,Priority,DueDate")
    ///     .orderby("DueDate asc")
    ///     .top(50)
    ///     .execute()
    ///     .await?;
    /// # Ok(()) }
    /// ```
    pub fn list_query(&self, list_title: impl Into<String>) -> ListQueryBuilder<'_> {
        ListQueryBuilder::new(self, list_title)
    }
}
