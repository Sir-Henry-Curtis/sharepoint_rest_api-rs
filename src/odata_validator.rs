/// Lightweight client-side validator for OData query parameters.
///
/// SharePoint REST endpoints accept `$filter`, `$select`, `$expand`, `$orderby`,
/// `$top`, and `$skip` as query parameters.  Common mistakes — unbalanced quotes,
/// empty strings, unknown operators — are easier to catch before the HTTP round-trip
/// than to decode from a 400 response.
///
/// # Usage
///
/// ```
/// use sharepoint_mcp::odata_validator::{ODataQueryError, validate_filter, validate_select};
///
/// validate_filter("Title eq 'Quarterly Report'").unwrap();
/// validate_select("Id,Title,Modified").unwrap();
/// ```

/// An error found in an OData query parameter.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct ODataQueryError {
    /// Which OData parameter contains the error.
    pub param: &'static str,
    /// Human-readable description of what is wrong.
    pub message: String,
}

impl std::fmt::Display for ODataQueryError {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        write!(f, "OData ${} error: {}", self.param, self.message)
    }
}

impl std::error::Error for ODataQueryError {}

fn check_blank(param: &'static str, value: &str) -> Result<(), ODataQueryError> {
    if value.trim().is_empty() {
        return Err(ODataQueryError { param, message: "value must not be blank".into() });
    }
    Ok(())
}

fn check_balanced_quotes(param: &'static str, value: &str) -> Result<(), ODataQueryError> {
    let mut in_single = false;
    let mut chars = value.chars().peekable();
    while let Some(c) = chars.next() {
        if c == '\'' {
            // OData uses '' to escape a literal single-quote inside a string literal
            if in_single && chars.peek() == Some(&'\'') {
                chars.next();
            } else {
                in_single = !in_single;
            }
        }
    }
    if in_single {
        return Err(ODataQueryError {
            param,
            message: "unbalanced single quotes in filter expression".into(),
        });
    }
    Ok(())
}

fn check_select_identifiers(param: &'static str, value: &str) -> Result<(), ODataQueryError> {
    for part in value.split(',') {
        let trimmed = part.trim();
        if trimmed.is_empty() {
            return Err(ODataQueryError {
                param,
                message: format!("empty field name in '{value}' — check for trailing commas"),
            });
        }
        // Field names may contain letters, digits, underscore, dot (for expand paths)
        // and a leading '*' for wildcard selects.
        if !trimmed.chars().all(|c| c.is_alphanumeric() || c == '_' || c == '.' || c == '*' || c == '/') {
            return Err(ODataQueryError {
                param,
                message: format!("field name '{trimmed}' contains unexpected characters"),
            });
        }
    }
    Ok(())
}

fn check_orderby(value: &str) -> Result<(), ODataQueryError> {
    for part in value.split(',') {
        let trimmed = part.trim();
        let (field, dir) = match trimmed.rsplit_once(' ') {
            Some((f, d)) => (f.trim(), Some(d.trim())),
            None => (trimmed, None),
        };
        if field.is_empty() {
            return Err(ODataQueryError {
                param: "orderby",
                message: "empty field name in orderby expression".into(),
            });
        }
        if let Some(d) = dir {
            let dl = d.to_lowercase();
            if dl != "asc" && dl != "desc" {
                return Err(ODataQueryError {
                    param: "orderby",
                    message: format!("invalid sort direction '{d}' — must be 'asc' or 'desc'"),
                });
            }
        }
    }
    Ok(())
}

/// Validate a `$filter` expression.
///
/// Checks for blank values and unbalanced single quotes.
pub fn validate_filter(value: &str) -> Result<(), ODataQueryError> {
    check_blank("filter", value)?;
    check_balanced_quotes("filter", value)?;
    Ok(())
}

/// Validate a `$select` field list (comma-separated field names).
pub fn validate_select(value: &str) -> Result<(), ODataQueryError> {
    check_blank("select", value)?;
    check_select_identifiers("select", value)?;
    Ok(())
}

/// Validate a `$expand` expression (comma-separated navigation property names).
pub fn validate_expand(value: &str) -> Result<(), ODataQueryError> {
    check_blank("expand", value)?;
    check_select_identifiers("expand", value)?;
    Ok(())
}

/// Validate a `$orderby` expression (comma-separated `field [asc|desc]` pairs).
pub fn validate_orderby(value: &str) -> Result<(), ODataQueryError> {
    check_blank("orderby", value)?;
    check_orderby(value)?;
    Ok(())
}

/// Validate all OData query parameters that are present.
///
/// Returns the first validation error found, or `Ok(())` if all parameters pass.
/// Pass `None` for any parameter that is not set.
///
/// # Example
///
/// ```
/// use sharepoint_mcp::odata_validator::validate_odata_params;
///
/// validate_odata_params(
///     Some("Title eq 'Report'"),
///     Some("Id,Title,Modified"),
///     None,
///     Some("Modified desc"),
/// ).unwrap();
/// ```
pub fn validate_odata_params(
    filter: Option<&str>,
    select: Option<&str>,
    expand: Option<&str>,
    orderby: Option<&str>,
) -> Result<(), ODataQueryError> {
    if let Some(f) = filter { validate_filter(f)?; }
    if let Some(s) = select { validate_select(s)?; }
    if let Some(e) = expand { validate_expand(e)?; }
    if let Some(o) = orderby { validate_orderby(o)?; }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn filter_valid() {
        validate_filter("Title eq 'Quarterly Report'").unwrap();
        validate_filter("Modified gt datetime'2024-01-01T00:00:00Z' and Status ne 'Closed'").unwrap();
        validate_filter("startswith(Title,'Q4')").unwrap();
    }

    #[test]
    fn filter_blank_errors() {
        assert!(validate_filter("  ").is_err());
    }

    #[test]
    fn filter_unbalanced_quote_errors() {
        let err = validate_filter("Title eq 'open").unwrap_err();
        assert_eq!(err.param, "filter");
        assert!(err.message.contains("unbalanced"));
    }

    #[test]
    fn filter_escaped_quote_is_ok() {
        // OData escapes ' as '' inside a string literal
        validate_filter("Title eq 'O''Brien''s Report'").unwrap();
    }

    #[test]
    fn select_valid() {
        validate_select("Id,Title,Modified,Author/Title").unwrap();
        validate_select("*").unwrap();
    }

    #[test]
    fn select_trailing_comma_errors() {
        let err = validate_select("Id,Title,").unwrap_err();
        assert!(err.message.contains("trailing comma") || err.message.contains("empty field"));
    }

    #[test]
    fn select_blank_errors() {
        assert!(validate_select("").is_err());
    }

    #[test]
    fn expand_valid() {
        validate_expand("Author,Editor").unwrap();
    }

    #[test]
    fn orderby_valid() {
        validate_orderby("Modified desc").unwrap();
        validate_orderby("Title asc,Modified desc").unwrap();
        validate_orderby("ID").unwrap();
    }

    #[test]
    fn orderby_invalid_direction_errors() {
        let err = validate_orderby("Title ascending").unwrap_err();
        assert!(err.message.contains("ascending") || err.message.contains("asc"));
    }

    #[test]
    fn orderby_empty_field_errors() {
        assert!(validate_orderby(",Modified").is_err());
    }

    #[test]
    fn validate_odata_params_all_none_ok() {
        validate_odata_params(None, None, None, None).unwrap();
    }

    #[test]
    fn validate_odata_params_stops_at_first_error() {
        let err = validate_odata_params(
            Some("Title eq 'open"),
            Some("Id,Title"),
            None,
            None,
        ).unwrap_err();
        assert_eq!(err.param, "filter");
    }
}
