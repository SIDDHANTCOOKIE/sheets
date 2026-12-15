//! The local relay's cache (Nostr events and the outbox of unsent publishes) in SQLite, in place of the
//! web build's IndexedDB. Mirrors `StorageAdapter` from @formstr/local-relay: the page sends and receives
//! events as JSON and this file never interprets them beyond their id.

use rusqlite::{params, Connection};
use serde_json::Value;
use std::path::Path;
use std::sync::Mutex;

pub struct RelayStore {
    db: Mutex<Connection>,
}

type Result<T> = std::result::Result<T, String>;

fn err(error: impl std::fmt::Display) -> String {
    error.to_string()
}

impl RelayStore {
    /// Opens the cache; a damaged file is set aside and a new one started (it is only a cache: the relays
    /// have everything). If even that fails, the cache lives in memory for this run.
    pub fn open_or_reset(path: &Path) -> Self {
        if let Ok(store) = Self::open(path) {
            return store;
        }
        let stamp = std::time::SystemTime::now()
            .duration_since(std::time::UNIX_EPOCH)
            .map(|d| d.as_secs())
            .unwrap_or(0);
        for suffix in ["", "-wal", "-shm"] {
            let mut from = path.as_os_str().to_owned();
            from.push(suffix);
            let mut to = from.clone();
            to.push(format!(".unreadable-{stamp}"));
            let _ = std::fs::rename(&from, &to);
        }
        log::error!("{} could not be opened; started a new relay cache", path.display());
        Self::open(path).unwrap_or_else(|error| {
            log::error!("relay cache kept in memory only: {error}");
            Self::init(Connection::open_in_memory().expect("in-memory SQLite")).expect("in-memory SQLite schema")
        })
    }

    pub fn open(path: &Path) -> rusqlite::Result<Self> {
        Self::init(Connection::open(path)?)
    }

    fn init(db: Connection) -> rusqlite::Result<Self> {
        db.execute_batch(
            "PRAGMA journal_mode = WAL;
             PRAGMA synchronous = NORMAL;
             CREATE TABLE IF NOT EXISTS events (id TEXT PRIMARY KEY, json TEXT NOT NULL);
             CREATE TABLE IF NOT EXISTS outbox (event_id TEXT PRIMARY KEY, json TEXT NOT NULL);",
        )?;
        // A damaged file can open fine and fail later: check it now, so open_or_reset can start a new one.
        let check: String = db.query_row("PRAGMA quick_check", [], |row| row.get(0))?;
        if check != "ok" {
            return Err(rusqlite::Error::SqliteFailure(
                rusqlite::ffi::Error::new(rusqlite::ffi::SQLITE_CORRUPT),
                Some(check),
            ));
        }
        Ok(Self { db: Mutex::new(db) })
    }

    /// Every stored event as one JSON array (built here, so the page parses it once).
    pub fn load_all(&self) -> Result<String> {
        self.load_json("SELECT json FROM events")
    }

    pub fn load_outbox(&self) -> Result<String> {
        self.load_json("SELECT json FROM outbox")
    }

    fn load_json(&self, sql: &str) -> Result<String> {
        let db = self.db.lock().unwrap();
        let mut statement = db.prepare(sql).map_err(err)?;
        let rows = statement.query_map([], |row| row.get::<_, String>(0)).map_err(err)?;
        let mut out = String::from("[");
        for (index, row) in rows.enumerate() {
            if index > 0 {
                out.push(',');
            }
            out.push_str(&row.map_err(err)?);
        }
        out.push(']');
        Ok(out)
    }

    pub fn put_events(&self, events: &[Value]) -> Result<()> {
        self.put("INSERT OR REPLACE INTO events (id, json) VALUES (?1, ?2)", events, "id")
    }

    pub fn put_outbox(&self, records: &[Value]) -> Result<()> {
        self.put("INSERT OR REPLACE INTO outbox (event_id, json) VALUES (?1, ?2)", records, "eventId")
    }

    fn put(&self, sql: &str, items: &[Value], id_field: &str) -> Result<()> {
        let mut db = self.db.lock().unwrap();
        let tx = db.transaction().map_err(err)?;
        {
            let mut statement = tx.prepare(sql).map_err(err)?;
            for item in items {
                let Some(id) = item.get(id_field).and_then(Value::as_str) else { continue };
                statement.execute(params![id, item.to_string()]).map_err(err)?;
            }
        }
        tx.commit().map_err(err)
    }

    pub fn delete_events(&self, ids: &[String]) -> Result<()> {
        self.delete("DELETE FROM events WHERE id = ?1", ids)
    }

    pub fn delete_outbox(&self, ids: &[String]) -> Result<()> {
        self.delete("DELETE FROM outbox WHERE event_id = ?1", ids)
    }

    fn delete(&self, sql: &str, ids: &[String]) -> Result<()> {
        let mut db = self.db.lock().unwrap();
        let tx = db.transaction().map_err(err)?;
        {
            let mut statement = tx.prepare(sql).map_err(err)?;
            for id in ids {
                statement.execute(params![id]).map_err(err)?;
            }
        }
        tx.commit().map_err(err)
    }

    pub fn clear(&self) -> Result<()> {
        self.db
            .lock()
            .unwrap()
            .execute_batch("DELETE FROM events; DELETE FROM outbox;")
            .map_err(err)
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use serde_json::json;

    #[test]
    fn events_and_outbox_round_trip() {
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("relay.db");
        let store = RelayStore::open(&path).unwrap();
        store
            .put_events(&[json!({"id": "a", "kind": 1, "content": "x"}), json!({"id": "b", "kind": 1})])
            .unwrap();
        store.put_events(&[json!({"id": "a", "kind": 1, "content": "y"})]).unwrap();
        store.put_outbox(&[json!({"eventId": "a", "pending": ["wss://r"], "attempts": 0, "nextAttemptAt": 0})]).unwrap();
        drop(store);

        let store = RelayStore::open(&path).unwrap();
        let events: Vec<Value> = serde_json::from_str(&store.load_all().unwrap()).unwrap();
        assert_eq!(events.len(), 2);
        assert!(events.iter().any(|e| e["id"] == "a" && e["content"] == "y"));
        let outbox: Vec<Value> = serde_json::from_str(&store.load_outbox().unwrap()).unwrap();
        assert_eq!(outbox[0]["pending"][0], "wss://r");

        store.delete_events(&["b".into()]).unwrap();
        store.delete_outbox(&["a".into()]).unwrap();
        assert_eq!(serde_json::from_str::<Vec<Value>>(&store.load_all().unwrap()).unwrap().len(), 1);
        assert_eq!(store.load_outbox().unwrap(), "[]");
        store.clear().unwrap();
        assert_eq!(store.load_all().unwrap(), "[]");
    }
}
