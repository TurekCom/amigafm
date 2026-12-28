//! Two windows can run at once, each with its own copy of the settings. A save
//! writes only what this window changed since its last load or save.

use serde_json::{Map, Value};
use std::collections::HashMap;

#[derive(Clone, Copy)]
enum Shape {
    /// One value. The later change wins.
    Whole,
    /// Independent fields or entries of a map.
    Fields(fn(&str) -> Shape),
    /// A fixed number of places, each one a value.
    Slots,
    List(List),
}

#[derive(Clone, Copy)]
struct List {
    /// What makes two items the same entry.
    key: fn(&Value) -> Value,
    /// Moving or changing an entry means that it was just used, so it belongs in the list again.
    recent: bool,
    item: &'static Shape,
}

impl List {
    const fn of(key: fn(&Value) -> Value) -> Self {
        Self { key, recent: false, item: &Shape::Whole }
    }

    const fn recent(self) -> Self {
        Self { recent: true, ..self }
    }
}

fn itself(item: &Value) -> Value {
    item.clone()
}

fn fields(item: &Value, names: &[&str]) -> Value {
    names.iter().map(|name| item[*name].clone()).collect()
}

fn whole(_: &str) -> Shape {
    Shape::Whole
}

fn settings(name: &str) -> Shape {
    match name {
        "view_options" | "keyboard_shortcuts" | "assigned_cloud_folders" => Shape::Fields(whole),
        "favorite_options" => Shape::Fields(|name| match name {
            "shortcuts" | "extra_shortcuts" => Shape::Slots,
            "aliases" => Shape::List(List::of(|item| item["favorite"].clone())),
            "remote" => Shape::List(List::of(itself)),
            _ => Shape::Whole,
        }),
        "file_applications" => Shape::Fields(|_| Shape::Fields(|name| match name {
            "apps" => Shape::List(List::of(itself)),
            _ => Shape::Whole,
        })),
        "search_library" => Shape::Fields(|name| match name {
            "history" => Shape::List(List::of(itself).recent()),
            "saved" => Shape::List(List::of(|item| item["name"].as_str().unwrap_or_default().to_lowercase().into())),
            _ => Shape::Whole,
        }),
        "quick_filters" => Shape::Slots,
        "favorite_directories" | "favorite_files" | "deferred_files" | "excluded_recent_folders" => {
            Shape::List(List::of(itself))
        }
        "recent_files" | "recent_transfer_folders" => Shape::List(List::of(itself).recent()),
        "recent_transfer_destinations" => {
            Shape::List(List::of(|item| fields(item, &["type", "profile_id", "path"])).recent())
        }
        "audio_positions" => Shape::List(List::of(|item| item["path"].clone()).recent()),
        "discovery_cache" => Shape::List(List::of(|item| item["host"].clone())),
        "network_resources" => Shape::List(List {
            item: &Shape::Fields(whole),
            ..List::of(|item| match item["profile_id"].as_str() {
                None | Some("") => fields(item, &["protocol", "host", "username", "default_directory"]),
                Some(id) => id.into(),
            })
        }),
        _ => Shape::Whole,
    }
}

/// Apply the changes between `base` and `mine` to `current`, the state saved by another window.
pub(super) fn merge(base: &Value, mine: &Value, current: &Value) -> Value {
    let mut merged = merge_value(Shape::Fields(settings), base, mine, current);
    keep_custom_filters(&mut merged, base, current);
    merged
}

fn merge_value(shape: Shape, base: &Value, mine: &Value, current: &Value) -> Value {
    if mine == base {
        return current.clone();
    }
    if current == base || current == mine {
        return mine.clone();
    }
    match shape {
        Shape::Whole => mine.clone(),
        Shape::Fields(shape) => {
            let empty = Map::new();
            let [base, mine, current] = [base, mine, current].map(|value| value.as_object().unwrap_or(&empty));
            let mut merged = Map::new();
            for name in current.keys().chain(mine.keys().filter(|name| !current.contains_key(*name))) {
                let [base, mine, current] = [base, mine, current].map(|map| map.get(name).unwrap_or(&Value::Null));
                let value = merge_value(shape(name), base, mine, current);
                if !value.is_null() {
                    merged.insert(name.clone(), value);
                }
            }
            merged.into()
        }
        Shape::Slots => {
            let [base, mine, current] = [base, mine, current].map(items);
            (0..mine.len().max(current.len())).map(|slot| {
                let [base, mine, current] = [base, mine, current].map(|items| items.get(slot).unwrap_or(&Value::Null));
                merge_value(Shape::Whole, base, mine, current)
            }).collect()
        }
        Shape::List(list) => merge_list(list, base, mine, current).into(),
    }
}

fn items(value: &Value) -> &[Value] {
    value.as_array().map_or(&[], Vec::as_slice)
}

/// The number tells apart equal keys, which old files can contain.
fn keyed<'a>(list: List, value: &'a Value) -> Vec<((String, usize), &'a Value)> {
    let mut seen = HashMap::new();
    items(value).iter().map(|item| {
        let key = (list.key)(item).to_string();
        let count = seen.entry(key.clone()).or_insert(0usize);
        *count += 1;
        ((key, *count), item)
    }).collect()
}

fn merge_list(list: List, base: &Value, mine: &Value, current: &Value) -> Vec<Value> {
    let [base, mine, current] = [base, mine, current].map(|value| keyed(list, value));
    let before: HashMap<_, _> = base.iter().enumerate()
        .map(|(index, (key, item))| (key, (index, *item))).collect();
    let now: HashMap<_, _> = mine.iter().map(|(key, item)| (key, *item)).collect();
    let mut merged: Vec<_> = current.iter().filter_map(|(key, item)| {
        let item = match (before.get(key), now.get(key)) {
            (Some(_), None) => return None,
            (Some((_, before)), Some(now)) => merge_value(*list.item, before, now, item),
            (None, Some(now)) => merge_value(*list.item, &Value::Null, now, item),
            (None, None) => (*item).clone(),
        };
        Some((key, item))
    }).collect();

    // Entries keep their order while others move in front of them, so from the end
    // the moved ones are those that break the previous order.
    let mut place = base.len();
    let mut placed: Vec<_> = mine.iter().enumerate().rev().filter_map(|(index, (key, item))| {
        let Some(&(old, before)) = before.get(key) else { return Some(index); };
        if old < place {
            place = old;
            return (list.recent && before != *item).then_some(index);
        }
        list.recent.then_some(index)
    }).collect();
    placed.reverse();
    for index in placed {
        let (key, item) = &mine[index];
        if !before.contains_key(key) && merged.iter().any(|(other, _)| other == &key) && !list.recent {
            continue;
        }
        merged.retain(|(other, _)| other != &key);
        let position = mine[..index].iter().rev()
            .find_map(|(previous, _)| merged.iter().position(|(other, _)| *other == previous))
            .map_or(0, |position| position + 1);
        merged.insert(position, (key, (*item).clone()));
    }
    merged.into_iter().map(|(_, item)| item).collect()
}

/// A custom filter exists only in its digit. Move it to a free one when both windows used that digit.
fn keep_custom_filters(merged: &mut Value, base: &Value, current: &Value) {
    let lost: Vec<_> = items(&current["quick_filters"]).iter()
        .filter(|filter| filter["type"] == "custom")
        .filter(|filter| !items(&base["quick_filters"]).contains(filter) && !items(&merged["quick_filters"]).contains(filter))
        .cloned().collect();
    let Some(slots) = merged.get_mut("quick_filters").and_then(Value::as_array_mut) else { return; };
    for (slot, filter) in slots.iter_mut().filter(|slot| slot.is_null()).zip(lost) {
        *slot = filter;
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use serde_json::json;

    fn merged(name: &str, base: Value, mine: Value, current: Value) -> Value {
        merge(&json!({ name: base }), &json!({ name: mine }), &json!({ name: current }))[name].clone()
    }

    #[test]
    fn additions_and_removals_of_both_windows_survive() {
        assert_eq!(merged("favorite_directories", json!(["a", "c", "d"]), json!(["a", "b", "d"]), json!(["a", "c", "e"])),
            json!(["a", "b", "e"]));
        // Changing the order alone must not bring a removed entry back.
        assert_eq!(merged("favorite_files", json!(["b", "a"]), json!(["a", "b", "c"]), json!(["b"])), json!(["b", "c"]));
        assert_eq!(merged("search_library", json!({"saved": [{"name": "Raport", "definition": 1}]}),
            json!({"saved": [{"name": "Raport", "definition": 2}]}), json!({"saved": [], "history": ["x"]})),
            json!({"saved": [], "history": ["x"]}));
        assert_eq!(merged("favorite_directories", Value::Null, json!(["a"]), json!(["b"])), json!(["a", "b"]));
    }

    #[test]
    fn recent_entries_go_to_the_front_and_removed_ones_stay_removed() {
        // This window opened c and x, the other one opened y and removed b.
        assert_eq!(merged("recent_files", json!(["a", "b", "c", "d"]), json!(["x", "c", "a", "b", "d"]), json!(["y", "a", "c", "d"])),
            json!(["x", "c", "y", "a", "d"]));
        // A file used again after its removal elsewhere is recent again.
        assert_eq!(merged("recent_files", json!(["a", "b"]), json!(["b", "a"]), json!(["a"])), json!(["b", "a"]));
        assert_eq!(merged("recent_files", json!(["a", "b"]), json!([]), json!(["c", "a", "b"])), json!(["c"]));
        assert_eq!(merged("audio_positions", json!([{"path": "a", "seconds": 1}]), json!([{"path": "a", "seconds": 9}]),
            json!([{"path": "b", "seconds": 5}, {"path": "a", "seconds": 1}])),
            json!([{"path": "a", "seconds": 9}, {"path": "b", "seconds": 5}]));
    }

    #[test]
    fn shortcuts_slots_and_connections_merge_one_by_one() {
        assert_eq!(merged("keyboard_shortcuts", json!({"1": ["a"], "2": ["b"]}), json!({"2": ["b"], "3": ["c"]}),
            json!({"1": ["a"], "2": ["z"], "4": ["d"]})), json!({"2": ["z"], "3": ["c"], "4": ["d"]}));
        assert_eq!(merged("favorite_options", json!({"shortcuts": [null, "a", null]}), json!({"shortcuts": ["x", "a", null]}),
            json!({"shortcuts": [null, null, "y"], "extra_shortcuts": [null, "z"]})),
            json!({"shortcuts": ["x", null, "y"], "extra_shortcuts": [null, "z"]}));
        let server = |id: &str, name: &str, password: &str| json!({"profile_id": id, "display_name": name, "encrypted_password": password});
        assert_eq!(merged("network_resources", json!([server("1", "dom", ""), server("2", "praca", "")]),
            json!([server("1", "dom", "x"), server("2", "praca", "y"), server("3", "nowy", "")]), json!([server("1", "Dom", "")])),
            json!([server("1", "Dom", "x"), server("3", "nowy", "")]));
    }

    #[test]
    fn two_custom_filters_for_one_digit_are_both_kept() {
        let custom = |name: &str| json!({"type": "custom", "name": name, "query": "*"});
        assert_eq!(merged("quick_filters", json!([1, null, null]), json!([1, custom("a"), null]), json!([1, custom("b"), null])),
            json!([1, custom("a"), custom("b")]));
        assert_eq!(merged("quick_filters", json!([custom("a"), null]), json!([null, null]), json!([custom("a"), 2])), json!([null, 2]));
    }
}
