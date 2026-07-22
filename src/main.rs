use rust_xlsxwriter::{Format, FormatAlign, Workbook, Worksheet};
use serde_json::Value;
use std::path::{Path, PathBuf};
use std::process::ExitCode;

fn main() -> ExitCode {
    let args: Vec<String> = std::env::args().collect();
    if args.len() < 2 {
        eprintln!(
            "TimelineToExcel\n\n\
             使い方: このアプリのアイコンに Google マップ タイムラインの JSON ファイルを\n\
             ドラッグ＆ドロップしてください。\n\n\
             出力: [元のファイル名]_converted.xlsx （同じフォルダに生成。同名がある場合は枝番を付与）"
        );
        wait_key();
        return ExitCode::from(1);
    }

    let mut exit = ExitCode::SUCCESS;
    for path in args.iter().skip(1) {
        let input = PathBuf::from(path);
        match run(&input) {
            Ok(out) => println!("完了: {}", out.display()),
            Err(e) => {
                eprintln!("エラー [{}]: {}", input.display(), e);
                exit = ExitCode::from(1);
            }
        }
    }

    if matches!(exit, ExitCode::SUCCESS) {
        std::thread::sleep(std::time::Duration::from_millis(1200));
    } else {
        wait_key();
    }
    exit
}

fn wait_key() {
    eprintln!("\nEnter キーを押すと終了します...");
    let mut s = String::new();
    let _ = std::io::stdin().read_line(&mut s);
}

fn run(input: &Path) -> Result<PathBuf, String> {
    if !input.exists() {
        return Err("ファイルが見つかりません".into());
    }
    let ext_ok = input
        .extension()
        .and_then(|e| e.to_str())
        .map(|e| e.eq_ignore_ascii_case("json"))
        .unwrap_or(false);
    if !ext_ok {
        return Err("JSON ファイル (.json) を指定してください".into());
    }

    let data = std::fs::read_to_string(input).map_err(|e| format!("読み込み失敗: {}", e))?;
    let root: Value = serde_json::from_str(&data).map_err(|e| format!("JSON 解析失敗: {}", e))?;

    let mut records: Vec<Record> = Vec::new();
    let mut points: Vec<RoutePoint> = Vec::new();

    if let Some(arr) = root.get("semanticSegments").and_then(|v| v.as_array()) {
        parse_new_format(arr, &mut records, &mut points);
    } else if let Some(arr) = root.get("timelineObjects").and_then(|v| v.as_array()) {
        parse_legacy_format(arr, &mut records, &mut points);
    } else if let Some(arr) = root.as_array() {
        parse_new_format(arr, &mut records, &mut points);
    } else {
        return Err(
            "Google マップ タイムラインのスキーマではありません (semanticSegments / timelineObjects が見つかりません)"
                .into(),
        );
    }

    if records.is_empty() {
        return Err("有効なデータが 1 件も見つかりませんでした".into());
    }

    records.sort_by(|a, b| a.start_key().cmp(&b.start_key()));

    let out_path = build_output_path(input);
    write_excel(&records, &points, &out_path).map_err(|e| format!("Excel 出力失敗: {}", e))?;
    Ok(out_path)
}

fn build_output_path(input: &Path) -> PathBuf {
    let stem = input
        .file_stem()
        .and_then(|s| s.to_str())
        .unwrap_or("timeline")
        .to_string();
    let dir = input.parent();

    let make = |suffix: &str| -> PathBuf {
        let filename = format!("{}_converted{}.xlsx", stem, suffix);
        match dir {
            Some(d) if !d.as_os_str().is_empty() => d.join(filename),
            _ => PathBuf::from(filename),
        }
    };

    let mut candidate = make("");
    if !candidate.exists() {
        return candidate;
    }
    let mut n = 2;
    loop {
        candidate = make(&format!("_{}", n));
        if !candidate.exists() {
            return candidate;
        }
        n += 1;
    }
}

// ---------- Record model ----------

enum Record {
    Visit(Visit),
    Activity(Activity),
}

struct Visit {
    id: String,
    start: String,
    end: String,
    name: String,
    address: String,
    lat: Option<f64>,
    lng: Option<f64>,
    confidence: Option<f64>,
}

struct Activity {
    id: String,
    start: String,
    end: String,
    mode: String,
    distance_m: Option<f64>,
    s_lat: Option<f64>,
    s_lng: Option<f64>,
    e_lat: Option<f64>,
    e_lng: Option<f64>,
}

struct RoutePoint {
    segment_id: String,
    seq: u32,
    time: String,
    lat: f64,
    lng: f64,
}

impl Record {
    fn start_key(&self) -> &str {
        match self {
            Record::Visit(v) => &v.start,
            Record::Activity(a) => &a.start,
        }
    }
}

// ---------- New format (semanticSegments) ----------

fn parse_new_format(arr: &[Value], out: &mut Vec<Record>, points: &mut Vec<RoutePoint>) {
    for (idx, seg) in arr.iter().enumerate() {
        let id = format!("S{:04}", idx + 1);
        let start = seg.get("startTime").and_then(|v| v.as_str()).unwrap_or("").to_string();
        let end = seg.get("endTime").and_then(|v| v.as_str()).unwrap_or("").to_string();
        if start.is_empty() {
            continue;
        }

        extract_route_points_new(seg, &id, points);

        if let Some(visit) = seg.get("visit") {
            let top = visit.get("topCandidate");
            let place_id = top
                .and_then(|t| t.get("placeId"))
                .and_then(|v| v.as_str())
                .unwrap_or("")
                .to_string();
            let semantic_type = top
                .and_then(|t| t.get("semanticType"))
                .and_then(|v| v.as_str())
                .unwrap_or("");
            let name = friendly_semantic_type(semantic_type);
            let latlng_str = top
                .and_then(|t| t.get("placeLocation"))
                .and_then(|p| p.get("latLng"))
                .and_then(|v| v.as_str());
            let (lat, lng) = latlng_str.and_then(parse_lat_lng).map(|(a, b)| (Some(a), Some(b))).unwrap_or((None, None));
            let confidence = visit
                .get("probability")
                .or_else(|| top.and_then(|t| t.get("probability")))
                .and_then(|v| v.as_f64());
            out.push(Record::Visit(Visit {
                id,
                start,
                end,
                name: if name.is_empty() { place_id.clone() } else { name.to_string() },
                address: place_id,
                lat,
                lng,
                confidence,
            }));
            continue;
        }

        if let Some(act) = seg.get("activity") {
            let mode_raw = act
                .get("topCandidate")
                .and_then(|t| t.get("type"))
                .and_then(|v| v.as_str())
                .unwrap_or("");
            let mode = translate_activity(mode_raw);
            let distance_m = act.get("distanceMeters").and_then(|v| v.as_f64());
            let (s_lat, s_lng) = act
                .get("start")
                .and_then(|s| s.get("latLng"))
                .and_then(|v| v.as_str())
                .and_then(parse_lat_lng)
                .map(|(a, b)| (Some(a), Some(b)))
                .unwrap_or((None, None));
            let (e_lat, e_lng) = act
                .get("end")
                .and_then(|s| s.get("latLng"))
                .and_then(|v| v.as_str())
                .and_then(parse_lat_lng)
                .map(|(a, b)| (Some(a), Some(b)))
                .unwrap_or((None, None));
            out.push(Record::Activity(Activity {
                id,
                start,
                end,
                mode,
                distance_m,
                s_lat,
                s_lng,
                e_lat,
                e_lng,
            }));
        }
    }
}

fn extract_route_points_new(seg: &Value, id: &str, points: &mut Vec<RoutePoint>) {
    if let Some(arr) = seg.get("timelinePath").and_then(|v| v.as_array()) {
        for (i, p) in arr.iter().enumerate() {
            let latlng = p.get("point").and_then(|v| v.as_str()).and_then(parse_lat_lng);
            if let Some((lat, lng)) = latlng {
                let time = p.get("time").and_then(|v| v.as_str()).unwrap_or("").to_string();
                points.push(RoutePoint {
                    segment_id: id.to_string(),
                    seq: (i + 1) as u32,
                    time,
                    lat,
                    lng,
                });
            }
        }
    }
}

// ---------- Legacy format (timelineObjects) ----------

fn parse_legacy_format(arr: &[Value], out: &mut Vec<Record>, points: &mut Vec<RoutePoint>) {
    for (idx, obj) in arr.iter().enumerate() {
        let id = format!("S{:04}", idx + 1);

        if let Some(pv) = obj.get("placeVisit") {
            let dur = pv.get("duration");
            let start = dur
                .and_then(|d| d.get("startTimestamp"))
                .and_then(|v| v.as_str())
                .unwrap_or("")
                .to_string();
            let end = dur
                .and_then(|d| d.get("endTimestamp"))
                .and_then(|v| v.as_str())
                .unwrap_or("")
                .to_string();
            let loc = pv.get("location");
            let name = loc
                .and_then(|l| l.get("name"))
                .and_then(|v| v.as_str())
                .unwrap_or("")
                .to_string();
            let address = loc
                .and_then(|l| l.get("address"))
                .and_then(|v| v.as_str())
                .unwrap_or("")
                .to_string();
            let lat = loc.and_then(|l| l.get("latitudeE7")).and_then(|v| v.as_i64()).map(e7_to_deg);
            let lng = loc.and_then(|l| l.get("longitudeE7")).and_then(|v| v.as_i64()).map(e7_to_deg);
            let confidence = pv.get("locationConfidence").and_then(|v| v.as_f64());
            out.push(Record::Visit(Visit {
                id,
                start,
                end,
                name,
                address,
                lat,
                lng,
                confidence,
            }));
            continue;
        }

        if let Some(seg) = obj.get("activitySegment") {
            let dur = seg.get("duration");
            let start = dur
                .and_then(|d| d.get("startTimestamp"))
                .and_then(|v| v.as_str())
                .unwrap_or("")
                .to_string();
            let end = dur
                .and_then(|d| d.get("endTimestamp"))
                .and_then(|v| v.as_str())
                .unwrap_or("")
                .to_string();
            let mode_raw = seg.get("activityType").and_then(|v| v.as_str()).unwrap_or("");
            let mode = translate_activity(mode_raw);
            let distance_m = seg
                .get("distance")
                .and_then(|v| v.as_f64())
                .or_else(|| seg.get("distanceMeters").and_then(|v| v.as_f64()));
            let s_loc = seg.get("startLocation");
            let e_loc = seg.get("endLocation");
            let s_lat = s_loc.and_then(|l| l.get("latitudeE7")).and_then(|v| v.as_i64()).map(e7_to_deg);
            let s_lng = s_loc.and_then(|l| l.get("longitudeE7")).and_then(|v| v.as_i64()).map(e7_to_deg);
            let e_lat = e_loc.and_then(|l| l.get("latitudeE7")).and_then(|v| v.as_i64()).map(e7_to_deg);
            let e_lng = e_loc.and_then(|l| l.get("longitudeE7")).and_then(|v| v.as_i64()).map(e7_to_deg);

            extract_route_points_legacy(seg, &id, points);

            out.push(Record::Activity(Activity {
                id,
                start,
                end,
                mode,
                distance_m,
                s_lat,
                s_lng,
                e_lat,
                e_lng,
            }));
        }
    }
}

fn extract_route_points_legacy(seg: &Value, id: &str, points: &mut Vec<RoutePoint>) {
    if let Some(arr) = seg
        .get("waypointPath")
        .and_then(|w| w.get("waypoints"))
        .and_then(|v| v.as_array())
    {
        for (i, p) in arr.iter().enumerate() {
            let lat = p.get("latE7").and_then(|v| v.as_i64()).map(e7_to_deg);
            let lng = p.get("lngE7").and_then(|v| v.as_i64()).map(e7_to_deg);
            if let (Some(lat), Some(lng)) = (lat, lng) {
                points.push(RoutePoint {
                    segment_id: id.to_string(),
                    seq: (i + 1) as u32,
                    time: String::new(),
                    lat,
                    lng,
                });
            }
        }
        return;
    }
    if let Some(arr) = seg
        .get("simplifiedRawPath")
        .and_then(|w| w.get("points"))
        .and_then(|v| v.as_array())
    {
        for (i, p) in arr.iter().enumerate() {
            let lat = p.get("latE7").and_then(|v| v.as_i64()).map(e7_to_deg);
            let lng = p.get("lngE7").and_then(|v| v.as_i64()).map(e7_to_deg);
            let time = p.get("timestamp").and_then(|v| v.as_str()).unwrap_or("").to_string();
            if let (Some(lat), Some(lng)) = (lat, lng) {
                points.push(RoutePoint {
                    segment_id: id.to_string(),
                    seq: (i + 1) as u32,
                    time,
                    lat,
                    lng,
                });
            }
        }
    }
}

// ---------- Helpers ----------

fn e7_to_deg(v: i64) -> f64 {
    (v as f64) / 1e7
}

fn parse_lat_lng(s: &str) -> Option<(f64, f64)> {
    let cleaned: String = s
        .chars()
        .filter(|c| !matches!(*c, '°' | ' ' | '\t'))
        .collect();
    let mut parts = cleaned.split(',');
    let lat: f64 = parts.next()?.parse().ok()?;
    let lng: f64 = parts.next()?.parse().ok()?;
    Some((lat, lng))
}

fn translate_activity(raw: &str) -> String {
    let key = raw.to_ascii_uppercase().replace(' ', "_").replace('-', "_");
    let s = match key.as_str() {
        "WALKING" | "ON_FOOT" => "徒歩",
        "RUNNING" => "ランニング",
        "CYCLING" | "IN_BICYCLE" | "IN_BICYCLE_VEHICLE" => "自転車",
        "IN_VEHICLE" | "IN_PASSENGER_VEHICLE" | "IN_CAR" => "車",
        "IN_BUS" => "バス",
        "IN_TRAIN" => "電車",
        "IN_SUBWAY" => "地下鉄",
        "IN_TRAM" | "IN_TROLLEYBUS" => "路面電車",
        "IN_FERRY" => "フェリー",
        "FLYING" | "IN_AIRPLANE" => "飛行機",
        "MOTORCYCLING" | "IN_MOTORCYCLE" => "バイク",
        "SAILING" => "船",
        "SKIING" => "スキー",
        "STILL" => "静止",
        "UNKNOWN_ACTIVITY_TYPE" | "" => "移動",
        _ => "",
    };
    if s.is_empty() {
        if raw.is_empty() { "移動".to_string() } else { raw.to_string() }
    } else {
        s.to_string()
    }
}

fn friendly_semantic_type(raw: &str) -> &str {
    match raw {
        "TYPE_HOME" | "INFERRED_HOME" | "HOME" => "自宅",
        "TYPE_WORK" | "INFERRED_WORK" | "WORK" => "職場",
        "TYPE_SEARCHED_ADDRESS" | "SEARCHED_ADDRESS" => "検索した住所",
        "TYPE_UNKNOWN" | "UNKNOWN" | "" => "",
        _ => "",
    }
}

fn parse_iso_secs(s: &str) -> Option<i64> {
    if s.len() < 19 {
        return None;
    }
    let b = s.as_bytes();
    if b[4] != b'-' || b[7] != b'-' || (b[10] != b'T' && b[10] != b' ') || b[13] != b':' || b[16] != b':' {
        return None;
    }
    let y: i64 = std::str::from_utf8(&b[0..4]).ok()?.parse().ok()?;
    let mo: i64 = std::str::from_utf8(&b[5..7]).ok()?.parse().ok()?;
    let d: i64 = std::str::from_utf8(&b[8..10]).ok()?.parse().ok()?;
    let h: i64 = std::str::from_utf8(&b[11..13]).ok()?.parse().ok()?;
    let mi: i64 = std::str::from_utf8(&b[14..16]).ok()?.parse().ok()?;
    let se: i64 = std::str::from_utf8(&b[17..19]).ok()?.parse().ok()?;
    let (y, mo) = if mo <= 2 { (y - 1, mo + 12) } else { (y, mo) };
    let era = y.div_euclid(400);
    let yoe = y - era * 400;
    let doy = (153 * (mo - 3) + 2) / 5 + d - 1;
    let doe = yoe * 365 + yoe / 4 - yoe / 100 + doy;
    let days = era * 146097 + doe - 719468;
    Some(days * 86400 + h * 3600 + mi * 60 + se)
}

fn duration_str(start: &str, end: &str) -> String {
    let (Some(a), Some(b)) = (parse_iso_secs(start), parse_iso_secs(end)) else {
        return String::new();
    };
    let mut secs = b - a;
    if secs < 0 {
        return String::new();
    }
    let h = secs / 3600;
    secs %= 3600;
    let m = secs / 60;
    let s = secs % 60;
    if h > 0 {
        format!("{}時間{:02}分", h, m)
    } else if m > 0 {
        format!("{}分{:02}秒", m, s)
    } else {
        format!("{}秒", s)
    }
}

fn distance_str(m: Option<f64>) -> String {
    match m {
        Some(v) if v >= 1000.0 => format!("{:.2} km", v / 1000.0),
        Some(v) => format!("{:.0} m", v),
        None => String::new(),
    }
}

fn coord_str(lat: Option<f64>, lng: Option<f64>) -> String {
    match (lat, lng) {
        (Some(a), Some(b)) => format!("{:.6}, {:.6}", a, b),
        _ => String::new(),
    }
}

// ---------- Excel writer ----------

fn write_excel(records: &[Record], points: &[RoutePoint], path: &Path) -> Result<(), Box<dyn std::error::Error>> {
    let mut wb = Workbook::new();
    let header = Format::new().set_bold().set_align(FormatAlign::Center);

    // Sheet 1: Chronological
    {
        let ws = wb.add_worksheet();
        ws.set_name("時系列")?;
        let headers = [
            "セグメントID",
            "日時（開始）",
            "日時（終了）",
            "種別",
            "名称 / 移動手段",
            "住所 / 出発地",
            "目的地",
            "滞在時間 / 移動距離",
            "緯度・経度",
        ];
        write_headers(ws, &headers, &header)?;
        for (i, rec) in records.iter().enumerate() {
            let r = (i + 1) as u32;
            match rec {
                Record::Visit(v) => {
                    ws.write_string(r, 0, &v.id)?;
                    ws.write_string(r, 1, &v.start)?;
                    ws.write_string(r, 2, &v.end)?;
                    ws.write_string(r, 3, "滞在")?;
                    ws.write_string(r, 4, &v.name)?;
                    ws.write_string(r, 5, &v.address)?;
                    ws.write_string(r, 6, "")?;
                    ws.write_string(r, 7, &duration_str(&v.start, &v.end))?;
                    ws.write_string(r, 8, &coord_str(v.lat, v.lng))?;
                }
                Record::Activity(a) => {
                    ws.write_string(r, 0, &a.id)?;
                    ws.write_string(r, 1, &a.start)?;
                    ws.write_string(r, 2, &a.end)?;
                    ws.write_string(r, 3, "移動")?;
                    ws.write_string(r, 4, &a.mode)?;
                    ws.write_string(r, 5, &coord_str(a.s_lat, a.s_lng))?;
                    ws.write_string(r, 6, &coord_str(a.e_lat, a.e_lng))?;
                    ws.write_string(r, 7, &distance_str(a.distance_m))?;
                    ws.write_string(r, 8, "")?;
                }
            }
        }
        set_widths(ws, &[10, 22, 22, 8, 24, 32, 32, 18, 26])?;
        ws.set_freeze_panes(1, 0)?;
    }

    // Sheet 2: Places
    {
        let ws = wb.add_worksheet();
        ws.set_name("場所")?;
        let headers = [
            "セグメントID",
            "到着日時",
            "出発日時",
            "場所名",
            "住所",
            "滞在時間",
            "緯度",
            "経度",
            "信頼度",
        ];
        write_headers(ws, &headers, &header)?;
        let mut r: u32 = 1;
        for rec in records {
            if let Record::Visit(v) = rec {
                ws.write_string(r, 0, &v.id)?;
                ws.write_string(r, 1, &v.start)?;
                ws.write_string(r, 2, &v.end)?;
                ws.write_string(r, 3, &v.name)?;
                ws.write_string(r, 4, &v.address)?;
                ws.write_string(r, 5, &duration_str(&v.start, &v.end))?;
                if let Some(la) = v.lat {
                    ws.write_number(r, 6, la)?;
                }
                if let Some(lo) = v.lng {
                    ws.write_number(r, 7, lo)?;
                }
                if let Some(c) = v.confidence {
                    ws.write_number(r, 8, c)?;
                }
                r += 1;
            }
        }
        set_widths(ws, &[10, 22, 22, 24, 36, 14, 12, 12, 10])?;
        ws.set_freeze_panes(1, 0)?;
    }

    // Sheet 3: Activities
    {
        let ws = wb.add_worksheet();
        ws.set_name("移動")?;
        let headers = [
            "セグメントID",
            "開始日時",
            "終了日時",
            "移動手段",
            "移動距離 (m)",
            "出発地座標",
            "目的地座標",
        ];
        write_headers(ws, &headers, &header)?;
        let mut r: u32 = 1;
        for rec in records {
            if let Record::Activity(a) = rec {
                ws.write_string(r, 0, &a.id)?;
                ws.write_string(r, 1, &a.start)?;
                ws.write_string(r, 2, &a.end)?;
                ws.write_string(r, 3, &a.mode)?;
                if let Some(m) = a.distance_m {
                    ws.write_number(r, 4, m)?;
                }
                ws.write_string(r, 5, &coord_str(a.s_lat, a.s_lng))?;
                ws.write_string(r, 6, &coord_str(a.e_lat, a.e_lng))?;
                r += 1;
            }
        }
        set_widths(ws, &[10, 22, 22, 14, 14, 26, 26])?;
        ws.set_freeze_panes(1, 0)?;
    }

    // Sheet 4: Route points
    {
        let ws = wb.add_worksheet();
        ws.set_name("経路点")?;
        let headers = ["セグメントID", "順番", "日時", "緯度", "経度"];
        write_headers(ws, &headers, &header)?;
        for (i, p) in points.iter().enumerate() {
            let r = (i + 1) as u32;
            ws.write_string(r, 0, &p.segment_id)?;
            ws.write_number(r, 1, p.seq as f64)?;
            ws.write_string(r, 2, &p.time)?;
            ws.write_number(r, 3, p.lat)?;
            ws.write_number(r, 4, p.lng)?;
        }
        set_widths(ws, &[10, 8, 22, 12, 12])?;
        ws.set_freeze_panes(1, 0)?;
    }

    wb.save(path)?;
    Ok(())
}

fn write_headers(
    ws: &mut Worksheet,
    headers: &[&str],
    fmt: &Format,
) -> Result<(), Box<dyn std::error::Error>> {
    for (c, h) in headers.iter().enumerate() {
        ws.write_string_with_format(0, c as u16, *h, fmt)?;
    }
    Ok(())
}

fn set_widths(ws: &mut Worksheet, widths: &[u16]) -> Result<(), Box<dyn std::error::Error>> {
    for (i, w) in widths.iter().enumerate() {
        ws.set_column_width(i as u16, *w as f64)?;
    }
    Ok(())
}
