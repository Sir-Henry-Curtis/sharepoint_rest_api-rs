use serde_json::{json, Value};

use crate::error::SpResult;
use super::{SharePointClient, unwrap_d, unwrap_results};

impl SharePointClient {
    pub async fn get_web(&self, site_url: Option<&str>) -> SpResult<Value> {
        let path = if let Some(url) = site_url {
            format!("/web?url='{}'", encode(url))
        } else {
            "/web".to_string()
        };
        let v = self.get(&path).await?;
        Ok(unwrap_d(v))
    }

    pub async fn get_webs(&self) -> SpResult<Vec<Value>> {
        let v = self.get("/web/webs").await?;
        Ok(unwrap_results(v))
    }

    pub async fn create_web(&self, title: &str, url: &str, description: &str, template: &str) -> SpResult<Value> {
        let body = json!({
            "parameters": {
                "__metadata": { "type": "SP.WebCreationInformation" },
                "Title": title,
                "Url": url,
                "Description": description,
                "WebTemplate": template,
                "Language": 1033
            }
        });
        let v = self.post("/web/webs/add", &body).await?;
        Ok(unwrap_d(v))
    }

    pub async fn update_web(&self, title: Option<&str>, description: Option<&str>) -> SpResult<Value> {
        let mut body = json!({
            "__metadata": { "type": "SP.Web" }
        });
        if let Some(t) = title {
            body["Title"] = json!(t);
        }
        if let Some(d) = description {
            body["Description"] = json!(d);
        }
        self.patch("/web", &body).await
    }

    pub async fn delete_web(&self) -> SpResult<Value> {
        self.delete("/web").await
    }

    pub async fn get_site_properties(&self) -> SpResult<Value> {
        let v = self.get("/site").await?;
        Ok(unwrap_d(v))
    }

    pub async fn get_regional_settings(&self) -> SpResult<Value> {
        let v = self.get("/web/regionalsettings").await?;
        Ok(unwrap_d(v))
    }

    pub async fn get_navigation(&self) -> SpResult<Value> {
        let v = self.get("/web/navigation").await?;
        Ok(unwrap_d(v))
    }

    // ── Theme / branding ──────────────────────────────────────────────────────

    /// Apply a named theme to the current web.
    ///
    /// `theme_name` is the internal theme identifier, e.g. `"Office"`, `"Teal"`.
    pub async fn apply_web_theme(&self, theme_name: &str) -> SpResult<Value> {
        let body = json!({ "name": theme_name });
        self.post("/web/applyWebTheme", &body).await
    }

    /// Set the site logo URL.
    ///
    /// `logo_url` should be a server-relative URL to the image file.
    pub async fn set_site_logo(&self, logo_url: &str) -> SpResult<Value> {
        let body = json!({
            "__metadata": { "type": "SP.Web" },
            "SiteLogoUrl": logo_url
        });
        self.patch("/web", &body).await
    }
}

fn encode(s: &str) -> String {
    s.replace('\'', "''")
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

    #[tokio::test]
    async fn get_web_returns_title() {
        let server = MockServer::start().await;
        Mock::given(method("GET")).and(path("/_api/web"))
            .respond_with(ResponseTemplate::new(200).set_body_json(
                serde_json::json!({"d": {"Title": "Acme Intranet", "Url": "http://sp/sites/acme"}})
            ))
            .mount(&server).await;

        let client = SharePointClient::new(cfg(&server.uri())).unwrap();
        let v = client.get_web(None).await.unwrap();
        assert_eq!(v["Title"], "Acme Intranet");
    }

    #[tokio::test]
    async fn get_webs_returns_array() {
        let server = MockServer::start().await;
        Mock::given(method("GET")).and(path("/_api/web/webs"))
            .respond_with(ResponseTemplate::new(200).set_body_json(
                serde_json::json!({"d": {"results": [{"Title": "Sub A"}, {"Title": "Sub B"}]}})
            ))
            .mount(&server).await;

        let client = SharePointClient::new(cfg(&server.uri())).unwrap();
        let webs = client.get_webs().await.unwrap();
        assert_eq!(webs.len(), 2);
        assert_eq!(webs[0]["Title"], "Sub A");
    }

    #[tokio::test]
    async fn get_site_properties_unwraps_d() {
        let server = MockServer::start().await;
        Mock::given(method("GET")).and(path("/_api/site"))
            .respond_with(ResponseTemplate::new(200).set_body_json(
                serde_json::json!({"d": {"Id": "abc-123", "Url": "http://sp"}})
            ))
            .mount(&server).await;

        let client = SharePointClient::new(cfg(&server.uri())).unwrap();
        let v = client.get_site_properties().await.unwrap();
        assert_eq!(v["Id"], "abc-123");
    }
}
