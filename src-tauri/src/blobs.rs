//! Chunks of big sheets kept on this computer: a spreadsheet file edited in place keeps its rows here, the same
//! encrypted chunks a cloud sheet keeps on Blossom servers, so the same code opens, edits and saves both.
//!
//!   blobs/<sheet id>/<sha256>
//!
//! Every chunk is checked against its hash when it is stored, and written to a temporary file first, so a chunk
//! is either whole or absent. A sheet's folder goes when the sheet does.

use sha2::{Digest, Sha256};
use std::collections::HashSet;
use std::fs;
use std::io;
use std::path::PathBuf;

pub struct BlobStore {
    dir: PathBuf,
}

fn valid_ns(ns: &str) -> bool {
    !ns.is_empty() && ns.len() <= 64 && ns.bytes().all(|b| b.is_ascii_alphanumeric() || b == b'-' || b == b'_')
}

fn valid_hash(hash: &str) -> bool {
    hash.len() == 64 && hash.bytes().all(|b| b.is_ascii_hexdigit() && !b.is_ascii_uppercase())
}

impl BlobStore {
    pub fn new(dir: PathBuf) -> Self {
        Self { dir }
    }

    fn ns_dir(&self, ns: &str) -> Result<PathBuf, String> {
        if !valid_ns(ns) {
            return Err("Bad sheet id.".into());
        }
        Ok(self.dir.join(ns))
    }

    fn path(&self, ns: &str, hash: &str) -> Result<PathBuf, String> {
        if !valid_hash(hash) {
            return Err("Bad chunk hash.".into());
        }
        Ok(self.ns_dir(ns)?.join(hash))
    }

    pub fn put(&self, ns: &str, hash: &str, bytes: &[u8]) -> Result<(), String> {
        let path = self.path(ns, hash)?;
        if hex::encode(Sha256::digest(bytes)) != hash {
            return Err("The chunk doesn't match its hash.".into());
        }
        if path.exists() {
            return Ok(());
        }
        fs::create_dir_all(path.parent().unwrap()).map_err(|e| e.to_string())?;
        crate::store::write_atomic(&path, bytes).map_err(|e| e.to_string())
    }

    pub fn get(&self, ns: &str, hash: &str) -> Result<Option<Vec<u8>>, String> {
        match fs::read(self.path(ns, hash)?) {
            Ok(bytes) => Ok(Some(bytes)),
            Err(error) if error.kind() == io::ErrorKind::NotFound => Ok(None),
            Err(error) => Err(error.to_string()),
        }
    }

    pub fn has(&self, ns: &str, hash: &str) -> Result<bool, String> {
        Ok(self.path(ns, hash)?.is_file())
    }

    pub fn delete(&self, ns: &str, hashes: &[String]) -> Result<(), String> {
        for hash in hashes {
            match fs::remove_file(self.path(ns, hash)?) {
                Err(error) if error.kind() != io::ErrorKind::NotFound => return Err(error.to_string()),
                _ => {}
            }
        }
        Ok(())
    }

    /// Deletes every chunk of the sheet except `keep` (the ones its current version uses). Returns how many went.
    pub fn sweep(&self, ns: &str, keep: &[String]) -> Result<usize, String> {
        let dir = self.ns_dir(ns)?;
        let keep: HashSet<&str> = keep.iter().map(String::as_str).collect();
        let Ok(entries) = fs::read_dir(&dir) else { return Ok(0) };
        let mut removed = 0;
        for entry in entries.flatten() {
            let name = entry.file_name().to_string_lossy().into_owned();
            // Temporary files of a write that never finished go too.
            if !keep.contains(name.as_str()) && fs::remove_file(entry.path()).is_ok() {
                removed += 1;
            }
        }
        Ok(removed)
    }

    /// Deletes a sheet's chunks altogether.
    pub fn drop_ns(&self, ns: &str) -> Result<(), String> {
        match fs::remove_dir_all(self.ns_dir(ns)?) {
            Err(error) if error.kind() != io::ErrorKind::NotFound => Err(error.to_string()),
            _ => Ok(()),
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn hash_of(bytes: &[u8]) -> String {
        hex::encode(Sha256::digest(bytes))
    }

    #[test]
    fn stores_checks_sweeps_and_drops_chunks() {
        let dir = tempfile::tempdir().unwrap();
        let store = BlobStore::new(dir.path().join("blobs"));
        let (a, b) = (b"chunk a".as_slice(), b"chunk b".as_slice());
        store.put("sheet1", &hash_of(a), a).unwrap();
        store.put("sheet1", &hash_of(b), b).unwrap();
        assert!(store.put("sheet1", &hash_of(a), b).is_err(), "a chunk must match its hash");
        assert_eq!(store.get("sheet1", &hash_of(a)).unwrap().unwrap(), a);
        assert!(store.get("sheet2", &hash_of(a)).unwrap().is_none());
        assert!(store.has("sheet1", &hash_of(b)).unwrap());

        assert_eq!(store.sweep("sheet1", &[hash_of(a)]).unwrap(), 1);
        assert!(!store.has("sheet1", &hash_of(b)).unwrap());

        store.put("sheet2", &hash_of(b), b).unwrap();
        store.drop_ns("sheet1").unwrap();
        assert!(store.get("sheet1", &hash_of(a)).unwrap().is_none());
        store.drop_ns("sheet2").unwrap();
        assert!(!store.has("sheet2", &hash_of(b)).unwrap());
    }

    #[test]
    fn refuses_names_that_could_reach_other_paths() {
        let dir = tempfile::tempdir().unwrap();
        let store = BlobStore::new(dir.path().to_path_buf());
        let hash = hash_of(b"x");
        assert!(store.put("../up", &hash, b"x").is_err());
        assert!(store.put("ok", "../../etc/passwd", b"x").is_err());
        assert!(store.get("ok", &hash.to_uppercase()).is_err());
        assert!(store.drop_ns("").is_err());
    }
}
