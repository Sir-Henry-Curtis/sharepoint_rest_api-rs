use serde_json::{json, Value};

use crate::error::SpResult;
use super::SharePointClient;

const PEOPLE_SOURCE_ID: &str = "B09A7990-05EA-4AF9-81EF-EDFAB16C4E31";

pub struct SearchQuery<'a> {
    pub querytext: &'a str,
    pub source_id: Option<&'a str>,
    pub select_properties: Option<&'a str>,
    pub start_row: Option<u32>,
    pub row_limit: Option<u32>,
    pub sort_list: Option<&'a str>,
    pub refiners: Option<&'a str>,
    pub refinement_filters: Option<&'a str>,
}

/// Flatten a SharePoint search Rows object (`{"results": [...]}`) into a
/// plain `Vec<{Key: Value}>` map — removing the verbose `Cells.results[{Key,Value}]`
/// wrapper that makes raw search responses hard for agents to consume.
pub fn normalize_search_rows(rows_obj: Value) -> Vec<Value> {
    let results = rows_obj
        .get("results")
        .and_then(Value::as_array)
        .cloned()
        .unwrap_or_default();

    results
        .into_iter()
        .map(|row| {
            let cells = row
                .pointer("/Cells/results")
                .and_then(Value::as_array)
                .cloned()
                .unwrap_or_default();
            let mut map = serde_json::Map::new();
            for cell in cells {
                if let (Some(k), Some(v)) = (cell["Key"].as_str(), cell.get("Value")) {
                    if !v.is_null() {
                        map.insert(k.to_string(), v.clone());
                    }
                }
            }
            Value::Object(map)
        })
        .collect()
}

impl SharePointClient {
    pub async fn search(&self, q: SearchQuery<'_>) -> SpResult<Value> {
        let mut params: Vec<(&str, String)> = vec![
            ("querytext", format!("'{}'", q.querytext.replace('\'', "''"))),
        ];
        if let Some(sid) = q.source_id {
            params.push(("sourceid", format!("'{}'", sid)));
        }
        if let Some(sp) = q.select_properties {
            params.push(("selectproperties", format!("'{}'", sp)));
        }
        if let Some(sr) = q.start_row {
            params.push(("startrow", sr.to_string()));
        }
        if let Some(rl) = q.row_limit {
            params.push(("rowlimit", rl.to_string()));
        }
        if let Some(sl) = q.sort_list {
            params.push(("sortlist", format!("'{}'", sl)));
        }
        if let Some(r) = q.refiners {
            params.push(("refiners", format!("'{}'", r)));
        }
        if let Some(rf) = q.refinement_filters {
            params.push(("refinementfilters", format!("'{}'", rf)));
        }
        let pairs: Vec<(&str, &str)> = params.iter().map(|(k, v)| (*k, v.as_str())).collect();
        let v = self.get_with_query("/search/query", &pairs).await?;
        Ok(v.pointer("/d/query/PrimaryQueryResult/RelevantResults/Table/Rows")
            .cloned()
            .unwrap_or(v))
    }

    /// POST-based search — identical parameters to `search` but avoids URL length
    /// limits for large queries with many select properties or refinement filters.
    pub async fn search_post(&self, q: SearchQuery<'_>) -> SpResult<Value> {
        let mut req = json!({
            "__metadata": { "type": "Microsoft.Office.Server.Search.REST.SearchRequest" },
            "Querytext": q.querytext
        });
        if let Some(sid) = q.source_id {
            req["SourceId"] = json!(sid);
        }
        if let Some(sp) = q.select_properties {
            let props: Vec<&str> = sp.split(',').map(str::trim).collect();
            req["SelectProperties"] = json!({
                "__metadata": { "type": "Collection(Edm.String)" },
                "results": props
            });
        }
        if let Some(sr) = q.start_row {
            req["StartRow"] = json!(sr);
        }
        if let Some(rl) = q.row_limit {
            req["RowLimit"] = json!(rl);
        }
        if let Some(sl) = q.sort_list {
            req["SortList"] = json!(sl);
        }
        if let Some(r) = q.refiners {
            req["Refiners"] = json!(r);
        }
        if let Some(rf) = q.refinement_filters {
            req["RefinementFilters"] = json!({
                "__metadata": { "type": "Collection(Edm.String)" },
                "results": [rf]
            });
        }
        let body = json!({ "request": req });
        let v = self.post("/search/postquery", &body).await?;
        Ok(v.pointer("/d/postquery/PrimaryQueryResult/RelevantResults/Table/Rows")
            .or_else(|| v.pointer("/d/query/PrimaryQueryResult/RelevantResults/Table/Rows"))
            .cloned()
            .unwrap_or(v))
    }

    pub async fn search_people(&self, query: &str, row_limit: Option<u32>) -> SpResult<Value> {
        self.search(SearchQuery {
            querytext: query,
            source_id: Some(PEOPLE_SOURCE_ID),
            select_properties: Some("AccountName,DisplayName,JobTitle,Department,WorkEmail,WorkPhone,Path"),
            start_row: None,
            row_limit,
            sort_list: None,
            refiners: None,
            refinement_filters: None,
        })
        .await
    }

    pub async fn suggest(&self, query: &str) -> SpResult<Value> {
        let params = [
            ("querytext", format!("'{}'", query.replace('\'', "''"))),
            ("inumberofquerysuggestions", "5".to_string()),
        ];
        let pairs: Vec<(&str, &str)> = params.iter().map(|(k, v)| (*k, v.as_str())).collect();
        self.get_with_query("/search/suggest", &pairs).await
    }

    /// Retrieve query suggestions (zero-prefix completions and popular queries).
    pub async fn get_query_suggestions(&self, query: &str, count: u32) -> SpResult<Value> {
        let params = [
            ("querytext", format!("'{}'", query.replace('\'', "''"))),
            ("inumberofquerysuggestions", count.to_string()),
            ("fprequerysuggestions", "true".to_string()),
            ("fhithighlighting", "false".to_string()),
        ];
        let pairs: Vec<(&str, &str)> = params.iter().map(|(k, v)| (*k, v.as_str())).collect();
        let v = self.get_with_query("/search/suggest", &pairs).await?;
        // Extract the Queries suggestions array from the verbose response
        let suggestions = v
            .pointer("/d/suggest/Queries/results")
            .cloned()
            .unwrap_or_else(|| json!([]));
        Ok(suggestions)
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use wiremock::{Mock, MockServer, ResponseTemplate};
    use wiremock::matchers::{method, path};

    fn cfg(base: &str) -> crate::config::Config {
        crate::config::Config {
            site_url: base.trim_end_matches('/').to_string(),
            auth: crate::config::AuthMode::None,
            tls_accept_invalid: false,
            timeout_secs: 5,
            read_only: false,
            max_retries: 0,
            max_concurrent: 0,
            audit_log: false,
        max_connections: 0,
        keep_alive_secs: 90,
        }
    }

    fn search_response(rows: serde_json::Value) -> serde_json::Value {
        serde_json::json!({
            "d": {
                "query": {
                    "PrimaryQueryResult": {
                        "RelevantResults": {
                            "Table": {
                                "Rows": rows
                            }
                        }
                    }
                }
            }
        })
    }

    #[tokio::test]
    async fn search_returns_rows() {
        let server = MockServer::start().await;
        Mock::given(method("GET")).and(path("/_api/search/query"))
            .respond_with(ResponseTemplate::new(200).set_body_json(
                search_response(serde_json::json!({
                    "results": [
                        {"Cells": {"results": [{"Key": "Title", "Value": "Annual Report"}]}},
                        {"Cells": {"results": [{"Key": "Title", "Value": "Q3 Summary"}]}}
                    ]
                }))
            ))
            .mount(&server).await;

        let client = SharePointClient::new(cfg(&server.uri())).unwrap();
        let result = client.search(SearchQuery {
            querytext: "annual",
            source_id: None,
            select_properties: None,
            start_row: None,
            row_limit: Some(10),
            sort_list: None,
            refiners: None,
            refinement_filters: None,
        }).await.unwrap();

        let rows = result["results"].as_array().unwrap();
        assert_eq!(rows.len(), 2);
    }

    #[tokio::test]
    async fn search_returns_empty_on_no_results() {
        let server = MockServer::start().await;
        Mock::given(method("GET")).and(path("/_api/search/query"))
            .respond_with(ResponseTemplate::new(200).set_body_json(
                search_response(serde_json::json!({"results": []}))
            ))
            .mount(&server).await;

        let client = SharePointClient::new(cfg(&server.uri())).unwrap();
        let result = client.search(SearchQuery {
            querytext: "nothing",
            source_id: None,
            select_properties: None,
            start_row: None,
            row_limit: Some(5),
            sort_list: None,
            refiners: None,
            refinement_filters: None,
        }).await.unwrap();

        let rows = result["results"].as_array().unwrap();
        assert!(rows.is_empty());
    }
}
