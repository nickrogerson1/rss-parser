use anyhow::{bail, Context, Result};
use chrono::Local;
use dotenvy::dotenv;
use feed_rs::{model::Entry, parser};
use futures::future::try_join_all;
use reqwest::Client;
use rust_xlsxwriter::{Color, Format, FormatAlign, Workbook};
use url::Url;
use html_escape::decode_html_entities;
use regex::Regex;
use std::{collections::HashSet, env, fs, path::Path, sync::LazyLock};


#[derive(Debug)]
struct AlertRow {
    alert_name: String,
    title: String,
    link: String,
    published: String,
    content: String,
}


#[tokio::main]
async fn main() -> Result<()> {
    dotenv().ok();

    let key_domains: Vec<String> = env::var("KEY_DOMAINS")
        .context("KEY_DOMAINS missing")?
        .split(',')
        .map(|s| s.trim().to_string())
        .filter(|s| !s.is_empty())
        .collect();
    if key_domains.is_empty() {
        bail!("KEY_DOMAINS must contain at least one domain.");
    }

    let output_path = resolve_output_path(env::args().nth(1));
    let urls = read_rss_urls("rss_urls.txt")?;
    if urls.is_empty() {
        bail!("rss_urls.txt is empty—add at least one RSS/Atom URL.");
    }

    let client = build_http_client()?;
    let rows = fetch_all_feeds(&client, &urls).await?;
    if rows.is_empty() {
        bail!("No entries were downloaded from the supplied feeds.");
    }

    let (mut deduped_rows, dupes_removed) = remove_duplicate_links(rows);
    if deduped_rows.is_empty() {
        bail!("All downloaded entries were duplicates (based on the Link column).");
    }

    if dupes_removed > 0 {
        println!("Removed {dupes_removed} duplicate entries (Link column).");
    }

    sort_rows_by_published(&mut deduped_rows);

    write_workbook(&deduped_rows, &output_path, &key_domains)?;
    println!("Saved {}", output_path);
    Ok(())
}

fn remove_duplicate_links(rows: Vec<AlertRow>) -> (Vec<AlertRow>, usize) {
    let mut seen = HashSet::new();
    let mut deduped = Vec::with_capacity(rows.len());
    let mut removed = 0;

    for row in rows {
        if seen.insert(row.link.clone()) {
            deduped.push(row);
        } else {
            removed += 1;
        }
    }

    (deduped, removed)
}


fn resolve_output_path(arg: Option<String>) -> String {
    arg.unwrap_or_else(|| format!("google_alerts_{}.xlsx", Local::now().format("%Y-%m-%d")))
}

fn read_rss_urls<P: AsRef<Path>>(path: P) -> Result<Vec<String>> {
    let content = fs::read_to_string(path).context("Failed to read rss_urls.txt")?;
    Ok(content
        .lines()
        .map(str::trim)
        .filter(|line| !line.is_empty() && !line.starts_with('#'))
        .map(|line| line.to_string())
        .collect())
}

fn build_http_client() -> Result<Client> {
    Client::builder()
        .user_agent("google-alerts-rss-parser/0.2 (+github.com)")
        .build()
        .context("Unable to create HTTP client")
}

async fn fetch_all_feeds(client: &Client, urls: &[String]) -> Result<Vec<AlertRow>> {
    let tasks = urls.iter().map(|url| fetch_feed(client, url));
    let results: Vec<Vec<AlertRow>> = try_join_all(tasks).await?;
    Ok(results.into_iter().flatten().collect())
}

async fn fetch_feed(client: &Client, feed_url: &str) -> Result<Vec<AlertRow>> {
    let response = client
        .get(feed_url)
        .send()
        .await
        .with_context(|| format!("Failed to fetch {feed_url}"))?
        .error_for_status()
        .with_context(|| format!("Feed request returned an error status for {feed_url}"))?;

    let bytes = response
        .bytes()
        .await
        .with_context(|| format!("Failed to read feed body for {feed_url}"))?;

    let feed = parser::parse(&bytes[..])
        .with_context(|| format!("Failed to parse feed contents from {feed_url}"))?;

    let alert_name = feed
        .title
        .as_ref()
        .map(|t| t.content.trim())
        .map(|title| title.strip_prefix("Google Alert - ").unwrap_or(title))
        .map(|t| t.to_string())
        .filter(|s| !s.is_empty())
        .unwrap_or_else(|| feed_url.to_string());

    Ok(feed
        .entries
        .iter()
        .map(|entry| entry_to_row(entry, &alert_name))
        .collect())
}

fn entry_to_row(entry: &Entry, alert_name: &str) -> AlertRow {
    let title = entry
        .title
        .as_ref()
        .map(|t| clean_html_text(&t.content))
        .unwrap_or_default();

    let link = extract_best_link(entry).unwrap_or_default();

    let published = entry
        .published
        .or(entry.updated)
        .map(|dt| dt.with_timezone(&Local).format("%Y-%m-%d %H:%M:%S").to_string())
        .unwrap_or_default();

    let content = entry_content(entry);

    AlertRow {
        alert_name: alert_name.to_string(),
        title,
        link,
        published,
        content,
    }
}

fn entry_content(entry: &Entry) -> String {
    let raw = if let Some(body) = entry.content.as_ref().and_then(|c| c.body.as_ref()) {
        body
    } else if let Some(summary) = entry.summary.as_ref() {
        &summary.content
    } else {
        ""
    };

    clean_html_text(raw)
}

static TAG_REGEX: LazyLock<Regex> =
    LazyLock::new(|| Regex::new(r"<[^>]+>").expect("valid regex"));

fn clean_html_text(raw: &str) -> String {
    let no_tags = TAG_REGEX.replace_all(raw, "");
    let decoded = decode_html_entities(&no_tags);
    decoded.replace('\u{00A0}', " ").trim().to_string()
}


fn write_workbook(rows: &[AlertRow], output_path: &str, key_domains: &[String]) -> Result<()> {
    let mut workbook = Workbook::new();
    let worksheet = workbook.add_worksheet();

    // Keep the header row visible.
    worksheet.set_freeze_panes(1, 0)?;

    // Column widths aligned with the order: Published | Link | Alert Name | Title | Content.
    worksheet.set_column_width(0, 22)?; // Published
    worksheet.set_column_width(1, 55)?; // Link
    worksheet.set_column_width(2, 20)?; // Alert Name
    worksheet.set_column_width(3, 50)?; // Title
    worksheet.set_column_width(4, 90)?; // Content

    let header_format = Format::new()
        .set_bold()
        .set_align(FormatAlign::Center)
        .set_background_color(Color::RGB(0xF2F2F2));

    let highlight_color = Color::RGB(0xFFF2CC);

    let published_format = Format::new();
    let published_highlight = Format::new().set_background_color(highlight_color);

    let alert_format = Format::new();
    let alert_highlight = Format::new().set_background_color(highlight_color);

    let link_format = Format::new().set_text_wrap();
    let link_highlight = Format::new().set_text_wrap().set_background_color(highlight_color);

    let title_format = Format::new().set_text_wrap();
    let title_highlight = Format::new().set_text_wrap().set_background_color(highlight_color);

    let content_format = Format::new().set_text_wrap();
    let content_highlight = Format::new().set_text_wrap().set_background_color(highlight_color);

    let headers = ["Published", "Link", "Alert Name", "Title", "Content"];
    for (col, header) in headers.iter().enumerate() {
        worksheet.write_string_with_format(0, col as u16, *header, &header_format)?;
    }

    for (idx, row) in rows.iter().enumerate() {
        let r = (idx + 1) as u32;
        let highlight = key_domains.iter().any(|domain| row.link.contains(domain.as_str()));

        let pfmt = if highlight { &published_highlight } else { &published_format };
        let lfmt = if highlight { &link_highlight } else { &link_format };
        let afmt = if highlight { &alert_highlight } else { &alert_format };
        let tfmt = if highlight { &title_highlight } else { &title_format };
        let cfmt = if highlight { &content_highlight } else { &content_format };

        worksheet.write_string_with_format(r, 0, &row.published, pfmt)?;
        worksheet.write_string_with_format(r, 1, &row.link, lfmt)?;
        worksheet.write_string_with_format(r, 2, &row.alert_name, afmt)?;
        worksheet.write_string_with_format(r, 3, &row.title, tfmt)?;
        worksheet.write_string_with_format(r, 4, &row.content, cfmt)?;
    }

    workbook.save(output_path)?;
    Ok(())
}


fn sort_rows_by_published(rows: &mut [AlertRow]) {
    rows.sort_by(|a, b| {
        let pa = parse_published_ts(&a.published);
        let pb = parse_published_ts(&b.published);

        match (pa, pb) {
            (Some(pa), Some(pb)) => pb.cmp(&pa), // descending (newest first)
            (Some(_), None) => std::cmp::Ordering::Less,
            (None, Some(_)) => std::cmp::Ordering::Greater,
            (None, None) => std::cmp::Ordering::Equal,
        }
    });
}

fn parse_published_ts(value: &str) -> Option<chrono::NaiveDateTime> {
    chrono::NaiveDateTime::parse_from_str(value, "%Y-%m-%d %H:%M:%S").ok()
}


fn extract_best_link(entry: &Entry) -> Option<String> {
    entry
        .links
        .iter()
        .find(|l| l.rel.as_deref() == Some("alternate"))
        .or_else(|| entry.links.iter().find(|l| l.media_type.as_deref() == Some("text/html")))
        .or_else(|| entry.links.first())
        .map(|l| clean_google_link(&l.href))
}


fn clean_google_link(raw_link: &str) -> String {
    if let Ok(url) = Url::parse(raw_link) {
        if let Some(host) = url.host_str() {
            if host.contains("google.") {
                for (key, val) in url.query_pairs() {
                    if key == "url" || key == "q" {
                        let decoded = val.into_owned();
                        if decoded.starts_with("http://") || decoded.starts_with("https://") {
                            return decoded;
                        }
                    }
                }
            }
        }
    }
    raw_link.to_string()
}