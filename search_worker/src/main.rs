use std::collections::{HashSet, VecDeque};
use std::fs;
use std::io::{self, BufRead, Write};
use std::path::{Path, PathBuf};

const MAX_APP_DEPTH: usize = 10;
const MAX_APP_ENTRIES: usize = 100_000;

#[derive(Clone)]
struct DirectoryItem {
    path: PathBuf,
    name: String,
    kind: &'static str,
}

fn main() {
    let stdin = io::stdin();
    let mut stdout = io::BufWriter::new(io::stdout());

    for line in stdin.lock().lines() {
        let Ok(line) = line else {
            break;
        };
        if line.trim() == "quit" {
            break;
        }

        handle_command(&line, &mut stdout);
        let _ = stdout.flush();
    }
}

fn handle_command(line: &str, out: &mut impl Write) {
    let fields: Vec<String> = line.split('\t').map(decode_field).collect();
    if fields.is_empty() {
        write_error(out, "empty command");
        return;
    }

    match fields[0].as_str() {
        "addon_dirs" => handle_addon_dirs(&fields, out),
        "scan" => handle_scan(&fields, out),
        "apps" => handle_apps(&fields, out),
        command => write_error(out, &format!("unknown command: {command}")),
    }
}

fn handle_addon_dirs(fields: &[String], out: &mut impl Write) {
    if fields.len() != 2 {
        write_error(out, "addon_dirs expects 1 path");
        return;
    }

    let root = Path::new(&fields[1]);
    for item in read_sorted_children(root) {
        if item.kind != "directory" {
            continue;
        }
        write_record(out, "PATH", &[path_to_string(&item.path)]);
    }
    write_end(out);
}

fn handle_scan(fields: &[String], out: &mut impl Write) {
    if fields.len() != 5 {
        write_error(out, "scan expects path, max_depth, max_entries, include_hidden");
        return;
    }

    let root = PathBuf::from(&fields[1]);
    let max_depth = fields[2].parse::<usize>().unwrap_or(0);
    let max_entries = fields[3].parse::<usize>().unwrap_or(0);
    let include_hidden = fields[4] == "1";

    let mut pending: VecDeque<(PathBuf, usize)> = VecDeque::from([(root.clone(), 0)]);
    let mut scanned = 0usize;

    'directories: while let Some((directory, depth)) = pending.pop_front() {
        for item in read_sorted_children(&directory) {
            if scanned >= max_entries {
                break 'directories;
            }
            if !include_hidden && item.name.starts_with('.') {
                continue;
            }

            scanned += 1;
            let absolute_path = path_to_string(&item.path);
            let relative_path = relative_path(&item.path, &root);
            write_record(
                out,
                "ENTRY",
                &[
                    item.kind.to_string(),
                    item.name.clone(),
                    relative_path,
                    absolute_path,
                ],
            );

            if depth + 1 < max_depth && item.kind == "directory" {
                pending.push_back((item.path, depth + 1));
            }
        }
    }

    write_end(out);
}

fn handle_apps(fields: &[String], out: &mut impl Write) {
    if fields.len() < 2 {
        write_error(out, "apps expects at least 1 root");
        return;
    }

    let mut seen: HashSet<String> = HashSet::new();
    let mut scanned = 0usize;
    for root in fields.iter().skip(1) {
        scan_apps(Path::new(root), 0, &mut scanned, &mut seen, out);
    }
    write_end(out);
}

fn scan_apps(
    root: &Path,
    depth: usize,
    scanned: &mut usize,
    seen: &mut HashSet<String>,
    out: &mut impl Write,
) {
    if depth > MAX_APP_DEPTH || *scanned >= MAX_APP_ENTRIES {
        return;
    }

    for item in read_sorted_children(root) {
        if *scanned >= MAX_APP_ENTRIES {
            return;
        }
        if item.kind != "directory" {
            continue;
        }

        *scanned += 1;
        if item.name.ends_with(".app") {
            let path = path_to_string(&item.path);
            if seen.insert(path.clone()) {
                write_record(out, "APP", &[path]);
            }
            continue;
        }

        scan_apps(&item.path, depth + 1, scanned, seen, out);
    }
}

fn read_sorted_children(root: &Path) -> Vec<DirectoryItem> {
    let Ok(entries) = fs::read_dir(root) else {
        return Vec::new();
    };

    let mut items: Vec<DirectoryItem> = entries
        .filter_map(Result::ok)
        .map(|entry| {
            let path = entry.path();
            let name = entry.file_name().to_string_lossy().into_owned();
            let kind = classify_path(&path);
            DirectoryItem { path, name, kind }
        })
        .collect();

    items.sort_by(|left, right| {
        let left_dir_rank = if left.kind == "directory" { 0 } else { 1 };
        let right_dir_rank = if right.kind == "directory" { 0 } else { 1 };
        left_dir_rank
            .cmp(&right_dir_rank)
            .then_with(|| left.name.to_lowercase().cmp(&right.name.to_lowercase()))
            .then_with(|| left.name.cmp(&right.name))
    });
    items
}

fn classify_path(path: &Path) -> &'static str {
    match fs::metadata(path) {
        Ok(metadata) if metadata.is_dir() => "directory",
        Ok(metadata) if metadata.is_file() => "file",
        _ => "path",
    }
}

fn relative_path(path: &Path, root: &Path) -> String {
    path.strip_prefix(root)
        .unwrap_or(path)
        .to_string_lossy()
        .into_owned()
}

fn path_to_string(path: &Path) -> String {
    path.to_string_lossy().into_owned()
}

fn write_record(out: &mut impl Write, prefix: &str, fields: &[String]) {
    let encoded: Vec<String> = fields.iter().map(|field| encode_field(field)).collect();
    let _ = writeln!(out, "{}\t{}", prefix, encoded.join("\t"));
}

fn write_error(out: &mut impl Write, message: &str) {
    write_record(out, "ERR", &[message.to_string()]);
    write_end(out);
}

fn write_end(out: &mut impl Write) {
    let _ = writeln!(out, "END");
}

fn encode_field(value: &str) -> String {
    let mut encoded = String::with_capacity(value.len());
    for ch in value.chars() {
        match ch {
            '%' => encoded.push_str("%25"),
            '\t' => encoded.push_str("%09"),
            '\n' => encoded.push_str("%0A"),
            '\r' => encoded.push_str("%0D"),
            _ => encoded.push(ch),
        }
    }
    encoded
}

fn decode_field(value: &str) -> String {
    let mut decoded = String::with_capacity(value.len());
    let bytes = value.as_bytes();
    let mut index = 0usize;

    while index < bytes.len() {
        if bytes[index] == b'%' && index + 2 < bytes.len() {
            match &value[index + 1..index + 3] {
                "25" => {
                    decoded.push('%');
                    index += 3;
                    continue;
                }
                "09" => {
                    decoded.push('\t');
                    index += 3;
                    continue;
                }
                "0A" => {
                    decoded.push('\n');
                    index += 3;
                    continue;
                }
                "0D" => {
                    decoded.push('\r');
                    index += 3;
                    continue;
                }
                _ => {}
            }
        }

        let ch = value[index..].chars().next().unwrap();
        decoded.push(ch);
        index += ch.len_utf8();
    }

    decoded
}
