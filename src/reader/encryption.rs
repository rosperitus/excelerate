//! Workbooks saved with a password to open.
//!
//! Excel 2010 and later encrypt an xlsx, xlsm or xlsb the same way: the zip
//! package is encrypted whole and put in a compound file next to a stream
//! saying how (MS-OFFCRYPTO 2.3.4.10, "agile" encryption). Decrypting gives
//! back the zip, which the ordinary readers take from there.
//!
//! Excel 2007 encrypted the same package with "standard" encryption: AES in
//! ECB mode under a key from 50,000 rounds of SHA-1. An xls is encrypted
//! inside its workbook stream instead, record by record, behind a
//! `FILEPASS` record; Excel 2002 and later use RC4 with a key made the `CryptoAPI` way,
//! Excel 97 and 2000 RC4 with a key from MD5 ([`decrypt_biff`]).
//!
//! ponytail: the XOR obfuscation of Excel 95 is refused with
//! [`Error::Encrypted`].

use crate::error::{Error, Result};
use crate::model::protection::unbase64;
use aes::cipher::{BlockCipherDecrypt, KeyInit};
use sha2::Digest;

/// The password Excel uses for a workbook encrypted only to be opened
/// read-only, and tries before asking for one.
pub const DEFAULT_PASSWORD: &str = "VelvetSweatshop";

/// The spin count a file may ask for. Excel writes 100,000; a file asking
/// for billions would hold the reader for hours on a password nobody typed.
const MAX_SPIN_COUNT: u32 = 10_000_000;

/// Whether `bytes` is a compound file holding an encrypted package.
#[must_use]
pub fn is_encrypted(bytes: &[u8]) -> bool {
    bytes.starts_with(&[0xD0, 0xCF, 0x11, 0xE0])
        && super::ole::Ole::new(bytes).is_ok_and(|ole| {
            ole.stream("EncryptionInfo").is_some() && ole.stream("EncryptedPackage").is_some()
        })
}

/// The zip package inside an encrypted workbook, opened with `password`.
///
/// # Errors
///
/// [`Error::WrongPassword`] when the password does not open it, and
/// [`Error::Encrypted`] when the encryption is not one this reads.
pub fn decrypt(bytes: &[u8], password: &str) -> Result<Vec<u8>> {
    let ole = super::ole::Ole::new(bytes).map_err(Error::Encrypted)?;
    let info = ole
        .stream("EncryptionInfo")
        .ok_or_else(|| Error::Encrypted("no EncryptionInfo stream".to_owned()))?;
    let package = ole
        .stream("EncryptedPackage")
        .ok_or_else(|| Error::Encrypted("no EncryptedPackage stream".to_owned()))?;
    // Version 4.4 with the agile flag; 2.2, 3.2 and 4.2 are the standard
    // encryption of Excel 2007.
    match info.get(..4) {
        Some([4, 0, 4, 0]) => {}
        Some([2..=4, 0, 2, 0]) => {
            return standard(info.get(4..).unwrap_or_default(), &package, password);
        }
        _ => {
            return Err(Error::Encrypted(
                "this version of encryption is not read".to_owned(),
            ));
        }
    }
    let xml = std::str::from_utf8(info.get(8..).unwrap_or_default())
        .map_err(|_| Error::Encrypted("EncryptionInfo is not UTF-8".to_owned()))?;
    let agile = Agile::parse(xml)?;
    let key = agile.secret_key(password)?;
    agile.package(&key, &package)
}

/// A hash the descriptor may name.
#[derive(Debug, Clone, Copy)]
pub(crate) enum Hash {
    Sha1,
    Sha256,
    Sha384,
    Sha512,
}

impl Hash {
    fn parse(name: &str) -> Result<Self> {
        match name {
            "SHA1" | "SHA-1" => Ok(Self::Sha1),
            "SHA256" => Ok(Self::Sha256),
            "SHA384" => Ok(Self::Sha384),
            "SHA512" => Ok(Self::Sha512),
            other => Err(Error::Encrypted(format!("hash {other} is not supported"))),
        }
    }

    /// The hash of the parts one after another.
    pub(crate) fn of(self, parts: &[&[u8]]) -> Vec<u8> {
        fn run<D: Digest>(parts: &[&[u8]]) -> Vec<u8> {
            let mut d = D::new();
            for part in parts {
                d.update(part);
            }
            d.finalize().to_vec()
        }
        match self {
            Self::Sha1 => run::<sha1::Sha1>(parts),
            Self::Sha256 => run::<sha2::Sha256>(parts),
            Self::Sha384 => run::<sha2::Sha384>(parts),
            Self::Sha512 => run::<sha2::Sha512>(parts),
        }
    }
}

/// One `keyData` or password `encryptedKey` of the descriptor: how a key is
/// made and what it encrypts.
#[derive(Debug, Default)]
struct Params {
    salt: Vec<u8>,
    hash: Option<Hash>,
    key_bits: usize,
    block_size: usize,
}

/// The descriptor of agile encryption.
#[derive(Debug, Default)]
struct Agile {
    /// What encrypts the package.
    data: Params,
    /// What encrypts the key, derived from the password.
    password: Params,
    spin_count: u32,
    verifier_input: Vec<u8>,
    verifier_hash: Vec<u8>,
    key_value: Vec<u8>,
}

/// Block keys of MS-OFFCRYPTO 2.3.4.13, one per thing the password unlocks.
pub(crate) const VERIFIER_INPUT_BLOCK: [u8; 8] = [0xFE, 0xA7, 0xD2, 0x76, 0x3B, 0x4B, 0x9E, 0x79];
pub(crate) const VERIFIER_HASH_BLOCK: [u8; 8] = [0xD7, 0xAA, 0x0F, 0x6D, 0x30, 0x61, 0x34, 0x4E];
pub(crate) const KEY_VALUE_BLOCK: [u8; 8] = [0x14, 0x6E, 0x0B, 0xE7, 0xAB, 0xAC, 0xD0, 0xD6];

/// The bytes a package is cut into, each encrypted with its own IV.
pub(crate) const SEGMENT: usize = 4096;

impl Agile {
    fn parse(xml: &str) -> Result<Self> {
        use quick_xml::events::Event;
        let bad = |what: &str| Error::Encrypted(format!("EncryptionInfo: {what}"));
        let mut reader = quick_xml::Reader::from_str(xml);
        let mut out = Self::default();
        let (mut saw_data, mut saw_password) = (false, false);
        loop {
            match reader.read_event() {
                Ok(Event::Start(e) | Event::Empty(e)) => {
                    let name = e.local_name();
                    let target = match name.as_ref() {
                        "keyData" => {
                            saw_data = true;
                            &mut out.data
                        }
                        // A certificate's key sits beside the password's.
                        "encryptedKey"
                            if e.name().as_ref().starts_with("p:")
                                || e.attributes()
                                    .flatten()
                                    .any(|a| a.key.local_name().as_ref() == "spinCount") =>
                        {
                            saw_password = true;
                            &mut out.password
                        }
                        _ => continue,
                    };
                    for a in e.attributes().flatten() {
                        let value = a
                            .normalized_value(quick_xml::XmlVersion::Implicit1_0)
                            .map_err(|_| bad("attribute"))?;
                        let base64 = || unbase64(&value).ok_or_else(|| bad("base64"));
                        match a.key.local_name().as_ref() {
                            "saltValue" => target.salt = base64()?,
                            "hashAlgorithm" => target.hash = Some(Hash::parse(&value)?),
                            "keyBits" => {
                                target.key_bits = value.parse().map_err(|_| bad("keyBits"))?;
                            }
                            "blockSize" => {
                                target.block_size = value.parse().map_err(|_| bad("blockSize"))?;
                            }
                            "cipherAlgorithm" if &*value != "AES" => {
                                return Err(Error::Encrypted(format!(
                                    "cipher {value} is not supported"
                                )));
                            }
                            "cipherChaining" if &*value != "ChainingModeCBC" => {
                                return Err(Error::Encrypted(format!(
                                    "chaining {value} is not supported"
                                )));
                            }
                            "spinCount" => {
                                out.spin_count = value.parse().map_err(|_| bad("spinCount"))?;
                            }
                            "encryptedVerifierHashInput" => out.verifier_input = base64()?,
                            "encryptedVerifierHashValue" => out.verifier_hash = base64()?,
                            "encryptedKeyValue" => out.key_value = base64()?,
                            _ => {}
                        }
                    }
                }
                Ok(Event::Eof) => break,
                Err(_) => return Err(bad("not XML")),
                _ => {}
            }
        }
        if !saw_data || !saw_password {
            return Err(Error::Encrypted(
                "no password key; a workbook encrypted to a certificate is not read".to_owned(),
            ));
        }
        if out.spin_count > MAX_SPIN_COUNT {
            return Err(bad("spin count out of range"));
        }
        Ok(out)
    }

    /// The key that encrypts the package, unlocked with the password.
    fn secret_key(&self, password: &str) -> Result<Vec<u8>> {
        let p = &self.password;
        let hash = p
            .hash
            .ok_or_else(|| Error::Encrypted("no hash algorithm".to_owned()))?;
        let utf16: Vec<u8> = password.encode_utf16().flat_map(u16::to_le_bytes).collect();
        let mut h = hash.of(&[&p.salt, &utf16]);
        for i in 0..self.spin_count {
            h = hash.of(&[&i.to_le_bytes(), &h]);
        }
        let key_for = |block: &[u8]| fit(hash.of(&[&h, block]), p.key_bits / 8, 0x36);
        let decrypt = |block: &[u8], data: &[u8]| cbc_decrypt(&key_for(block), &p.salt, data);

        let input = decrypt(&VERIFIER_INPUT_BLOCK, &self.verifier_input)?;
        let expected = decrypt(&VERIFIER_HASH_BLOCK, &self.verifier_hash)?;
        let input = input.get(..p.salt.len()).unwrap_or(&input);
        let got = hash.of(&[input]);
        if expected.get(..got.len()) != Some(got.as_slice()) {
            return Err(Error::WrongPassword);
        }
        let mut key = decrypt(&KEY_VALUE_BLOCK, &self.key_value)?;
        key.truncate(self.data.key_bits / 8);
        Ok(key)
    }

    /// The zip package: a length, then segments decrypted each with an IV of
    /// its own number.
    fn package(&self, key: &[u8], stream: &[u8]) -> Result<Vec<u8>> {
        let d = &self.data;
        let hash = d
            .hash
            .ok_or_else(|| Error::Encrypted("no hash algorithm".to_owned()))?;
        let (size, body) = stream
            .split_first_chunk::<8>()
            .ok_or_else(|| Error::Encrypted("EncryptedPackage too short".to_owned()))?;
        let mut out = Vec::with_capacity(body.len());
        for (i, segment) in body.chunks(SEGMENT).enumerate() {
            let index = u32::try_from(i)
                .map_err(|_| Error::Encrypted("EncryptedPackage too long".to_owned()))?;
            let iv = fit(
                hash.of(&[&d.salt, &index.to_le_bytes()]),
                d.block_size,
                0x36,
            );
            out.extend(cbc_decrypt(key, &iv, segment)?);
        }
        // The size is the file's word; it never makes the output longer.
        let size = usize::try_from(u64::from_le_bytes(*size)).unwrap_or(usize::MAX);
        out.truncate(size);
        Ok(out)
    }
}

/// A hash cut or padded to `len` bytes, as MS-OFFCRYPTO 2.3.4.12 derives a
/// key or an IV.
pub(crate) fn fit(mut bytes: Vec<u8>, len: usize, pad: u8) -> Vec<u8> {
    bytes.resize(len, pad);
    bytes
}

/// AES in CBC mode, without padding: the format pads to the block itself.
fn cbc_decrypt(key: &[u8], iv: &[u8], data: &[u8]) -> Result<Vec<u8>> {
    fn run<C: BlockCipherDecrypt<BlockSize = aes::cipher::consts::U16> + KeyInit>(
        key: &[u8],
        iv: &[u8],
        data: &[u8],
    ) -> Result<Vec<u8>> {
        let cipher =
            C::new_from_slice(key).map_err(|_| Error::Encrypted("key length".to_owned()))?;
        let mut previous: [u8; 16] = iv
            .get(..16)
            .and_then(|iv| iv.try_into().ok())
            .ok_or_else(|| Error::Encrypted("IV shorter than a block".to_owned()))?;
        let mut out = Vec::with_capacity(data.len());
        for chunk in data.chunks(16) {
            let Ok(block) = <[u8; 16]>::try_from(chunk) else {
                return Err(Error::Encrypted("data is not whole blocks".to_owned()));
            };
            let mut plain = block.into();
            cipher.decrypt_block(&mut plain);
            out.extend(plain.iter().zip(previous).map(|(p, v)| p ^ v));
            previous = block;
        }
        Ok(out)
    }
    match key.len() {
        16 => run::<aes::Aes128>(key, iv, data),
        24 => run::<aes::Aes192>(key, iv, data),
        32 => run::<aes::Aes256>(key, iv, data),
        n => Err(Error::Encrypted(format!("an AES key of {n} bytes"))),
    }
}

/// A little-endian `u32` at `at`, if the bytes reach that far.
fn u32_at(bytes: &[u8], at: usize) -> Option<u32> {
    Some(u32::from_le_bytes(
        bytes.get(at..at.checked_add(4)?)?.try_into().ok()?,
    ))
}

/// The salt, encrypted verifier and encrypted verifier hash of an
/// `EncryptionVerifier` (MS-OFFCRYPTO 2.3.3), the hash `hash_len` long.
fn verifier(bytes: &[u8], hash_len: usize) -> Option<(&[u8], &[u8], &[u8])> {
    let salt = bytes.get(4..20)?;
    let verifier = bytes.get(20..36)?;
    let hash = bytes.get(40..40 + hash_len)?;
    Some((salt, verifier, hash))
}

/// The `EncryptionHeader` of standard and `CryptoAPI` encryption, after its
/// flags: the algorithm, the key size in bits, and what follows it.
fn header(bytes: &[u8]) -> Result<(u32, u32, &[u8])> {
    let bad = || Error::Encrypted("EncryptionHeader too short".to_owned());
    let size = usize::try_from(u32_at(bytes, 4).ok_or_else(bad)?).map_err(|_| bad())?;
    let header = bytes
        .get(8..8usize.checked_add(size).ok_or_else(bad)?)
        .ok_or_else(bad)?;
    let algorithm = u32_at(header, 8).ok_or_else(bad)?;
    let bits = u32_at(header, 16).ok_or_else(bad)?;
    Ok((algorithm, bits, bytes.get(8 + size..).unwrap_or_default()))
}

fn utf16(password: &str) -> Vec<u8> {
    password.encode_utf16().flat_map(u16::to_le_bytes).collect()
}

/// Standard encryption of Excel 2007 (MS-OFFCRYPTO 2.3.4.5 and 2.3.4.7):
/// `info` is the `EncryptionInfo` stream after its version.
fn standard(info: &[u8], package: &[u8], password: &str) -> Result<Vec<u8>> {
    let (algorithm, bits, rest) = header(info)?;
    if !(0x660E..=0x6610).contains(&algorithm) {
        return Err(Error::Encrypted(format!(
            "cipher {algorithm:#x} is not supported"
        )));
    }
    let (salt, encrypted_verifier, encrypted_hash) = verifier(rest, 32)
        .ok_or_else(|| Error::Encrypted("EncryptionVerifier too short".to_owned()))?;
    let sha1 = Hash::Sha1;
    let mut h = sha1.of(&[salt, &utf16(password)]);
    for i in 0..50_000u32 {
        h = sha1.of(&[&i.to_le_bytes(), &h]);
    }
    let last = sha1.of(&[&h, &0u32.to_le_bytes()]);
    let pad = |byte: u8| {
        let mut buf = [byte; 64];
        for (b, x) in buf.iter_mut().zip(&last) {
            *b ^= x;
        }
        sha1.of(&[&buf])
    };
    let mut key = pad(0x36);
    key.extend(pad(0x5C));
    key.truncate(usize::try_from(bits / 8).unwrap_or(0));
    let plain = ecb_decrypt(&key, encrypted_verifier)?;
    let expected = ecb_decrypt(&key, encrypted_hash)?;
    if expected.get(..20) != Some(sha1.of(&[&plain]).as_slice()) {
        return Err(Error::WrongPassword);
    }
    let (size, body) = package
        .split_first_chunk::<8>()
        .ok_or_else(|| Error::Encrypted("EncryptedPackage too short".to_owned()))?;
    let whole = body.len() - body.len() % 16;
    let mut out = ecb_decrypt(&key, &body[..whole])?;
    let size = usize::try_from(u64::from_le_bytes(*size)).unwrap_or(usize::MAX);
    out.truncate(size);
    Ok(out)
}

/// AES in ECB mode, without padding.
fn ecb_decrypt(key: &[u8], data: &[u8]) -> Result<Vec<u8>> {
    fn run<C: BlockCipherDecrypt<BlockSize = aes::cipher::consts::U16> + KeyInit>(
        key: &[u8],
        data: &[u8],
    ) -> Result<Vec<u8>> {
        let cipher =
            C::new_from_slice(key).map_err(|_| Error::Encrypted("key length".to_owned()))?;
        let mut out = Vec::with_capacity(data.len());
        for chunk in data.chunks(16) {
            let Ok(block) = <[u8; 16]>::try_from(chunk) else {
                return Err(Error::Encrypted("data is not whole blocks".to_owned()));
            };
            let mut plain = block.into();
            cipher.decrypt_block(&mut plain);
            out.extend_from_slice(&plain);
        }
        Ok(out)
    }
    match key.len() {
        16 => run::<aes::Aes128>(key, data),
        24 => run::<aes::Aes192>(key, data),
        32 => run::<aes::Aes256>(key, data),
        n => Err(Error::Encrypted(format!("an AES key of {n} bytes"))),
    }
}

/// `FILEPASS`, the record an encrypted xls carries after its first `BOF`.
const FILEPASS: u16 = 0x002F;

/// Records an xls never encrypts (MS-XLS 2.2.10): `BOF`, `FILEPASS`,
/// `USREXCL`, `FILELOCK`, `INTERFACEHDR`, `RRDINFO`, `RRDHEAD`.
const CLEAR: [u16; 7] = [0x0809, FILEPASS, 0x0194, 0x0195, 0x00E1, 0x0196, 0x0138];

/// `BOUNDSHEET`, whose first four bytes - the sheet's offset - stay clear.
const BOUNDSHEET: u16 = 0x0085;

/// The bytes of RC4 the stream is encrypted with in each 1024 of it.
const RC4_BLOCK: usize = 1024;

/// An xls workbook stream decrypted, if it is encrypted: `None` when it
/// has no `FILEPASS`. The `FILEPASS` record becomes an empty record of the
/// same length, so every offset in the stream still holds.
///
/// # Errors
/// [`Error::WrongPassword`] when the password does not open it, and
/// [`Error::Encrypted`] for the XOR obfuscation of Excel 95, which is not
/// read.
pub fn decrypt_biff(stream: &[u8], password: &str) -> Result<Option<Vec<u8>>> {
    let record = |at: usize| {
        let id = u16::from_le_bytes(stream.get(at..at + 2)?.try_into().ok()?);
        let len = usize::from(u16::from_le_bytes(
            stream.get(at + 2..at + 4)?.try_into().ok()?,
        ));
        Some((id, at + 4, len))
    };
    // `FILEPASS` stands among the first records of the globals.
    let mut at = 0;
    let filepass = loop {
        let Some((id, data, len)) = record(at) else {
            return Ok(None);
        };
        match id {
            FILEPASS => break (at, data, len),
            0x000A => return Ok(None),
            _ => at = data + len,
        }
    };
    let info = stream
        .get(filepass.1..filepass.1 + filepass.2)
        .unwrap_or_default();
    let unread = |what: &str| Err(Error::Encrypted(format!("{what} is not read")));
    let key_for: Box<dyn Fn(u32) -> Vec<u8>> = match (info.get(..2), info.get(2..6)) {
        (Some([1, 0]), Some([2..=4, 0, 2, 0])) => {
            Box::new(cryptoapi(info.get(6..).unwrap_or_default(), password)?)
        }
        (Some([1, 0]), Some([1, 0, 1, 0])) => {
            Box::new(plain_rc4(info.get(6..).unwrap_or_default(), password)?)
        }
        (Some([1, 0]), _) => return unread("this version of RC4 encryption"),
        _ => return unread("the XOR obfuscation of Excel 95"),
    };
    // Which bytes are encrypted: the data of every record but the clear
    // ones, and of `BOUNDSHEET` all but its first four bytes.
    let mut encrypted = vec![false; stream.len()];
    let mut at = 0;
    while let Some((id, data, len)) = record(at) {
        let end = (data + len).min(stream.len());
        let from = match id {
            id if CLEAR.contains(&id) => end,
            BOUNDSHEET => (data + 4).min(end),
            _ => data,
        };
        encrypted[from..end].fill(true);
        at = data + len;
    }
    let mut out = stream.to_vec();
    for (block, chunk) in out.chunks_mut(RC4_BLOCK).enumerate() {
        let start = block * RC4_BLOCK;
        if !encrypted[start..start + chunk.len()].contains(&true) {
            continue;
        }
        let block = u32::try_from(block)
            .map_err(|_| Error::Encrypted("workbook stream too long".to_owned()))?;
        let stream = rc4(&key_for(block), chunk.len());
        for (i, byte) in chunk.iter_mut().enumerate() {
            if encrypted[start + i] {
                *byte ^= stream[i];
            }
        }
    }
    let (at, data, len) = filepass;
    out[at..at + 2].fill(0);
    out[data..(data + len).min(stream.len())].fill(0);
    Ok(Some(out))
}

/// The key of each 1024-byte block of RC4 `CryptoAPI` encryption (MS-OFFCRYPTO
/// 2.3.5.2), checked against the verifier first. `info` is the `FILEPASS`
/// data after the encryption type and version.
fn cryptoapi(info: &[u8], password: &str) -> Result<impl Fn(u32) -> Vec<u8>> {
    let (_, bits, rest) = header(info)?;
    // Zero means 40 bits, as in the first CryptoAPI providers.
    let bits = if bits == 0 { 40 } else { bits };
    let (salt, encrypted_verifier, encrypted_hash) = verifier(rest, 20)
        .ok_or_else(|| Error::Encrypted("EncryptionVerifier too short".to_owned()))?;
    let base = Hash::Sha1.of(&[salt, &utf16(password)]);
    let key_for = move |block: u32| {
        let mut key = Hash::Sha1.of(&[&base, &block.to_le_bytes()]);
        if bits == 40 {
            key.truncate(5);
            key.resize(16, 0);
        } else {
            key.truncate(usize::try_from(bits / 8).unwrap_or(16));
        }
        key
    };
    let stream = rc4(&key_for(0), 36);
    let plain: Vec<u8> = encrypted_verifier
        .iter()
        .zip(&stream)
        .map(|(a, b)| a ^ b)
        .collect();
    let hash: Vec<u8> = encrypted_hash
        .iter()
        .zip(&stream[16..])
        .map(|(a, b)| a ^ b)
        .collect();
    if Hash::Sha1.of(&[&plain]) != hash {
        return Err(Error::WrongPassword);
    }
    Ok(key_for)
}

/// The key of each 1024-byte block of the RC4 encryption of Excel 97 and
/// 2000 (MS-OFFCRYPTO 2.3.6.2), checked against the verifier first. `info`
/// is the `FILEPASS` data after the encryption type and version: the salt,
/// the encrypted verifier and its encrypted MD5, sixteen bytes each.
fn plain_rc4(info: &[u8], password: &str) -> Result<impl Fn(u32) -> Vec<u8>> {
    use md5::{Digest, Md5};
    let short = || Error::Encrypted("RC4EncryptionHeader too short".to_owned());
    let salt = info.get(..16).ok_or_else(short)?;
    let encrypted_verifier = info.get(16..32).ok_or_else(short)?;
    let encrypted_hash = info.get(32..48).ok_or_else(short)?;
    // Five bytes of the password's hash, then sixteen rounds of them with
    // the salt, cut to five bytes again.
    let password = Md5::digest(utf16(password));
    let mut rounds = Vec::with_capacity(16 * 21);
    for _ in 0..16 {
        rounds.extend_from_slice(&password[..5]);
        rounds.extend_from_slice(salt);
    }
    let base = Md5::digest(&rounds)[..5].to_vec();
    let key_for = move |block: u32| {
        let mut hasher = Md5::new();
        hasher.update(&base);
        hasher.update(block.to_le_bytes());
        hasher.finalize().to_vec()
    };
    let stream = rc4(&key_for(0), 32);
    let plain: Vec<u8> = encrypted_verifier
        .iter()
        .zip(&stream)
        .map(|(a, b)| a ^ b)
        .collect();
    let hash: Vec<u8> = encrypted_hash
        .iter()
        .zip(&stream[16..])
        .map(|(a, b)| a ^ b)
        .collect();
    if Md5::digest(&plain)[..] != hash[..] {
        return Err(Error::WrongPassword);
    }
    Ok(key_for)
}

/// `len` bytes of the RC4 keystream of `key`.
fn rc4(key: &[u8], len: usize) -> Vec<u8> {
    let mut s: [u8; 256] = std::array::from_fn(|i| u8::try_from(i).unwrap_or(0));
    let mut j = 0u8;
    for i in 0..256 {
        j = j.wrapping_add(s[i]).wrapping_add(key[i % key.len()]);
        s.swap(i, usize::from(j));
    }
    let (mut i, mut j) = (0u8, 0u8);
    (0..len)
        .map(|_| {
            i = i.wrapping_add(1);
            j = j.wrapping_add(s[usize::from(i)]);
            s.swap(usize::from(i), usize::from(j));
            s[usize::from(s[usize::from(i)].wrapping_add(s[usize::from(j)]))]
        })
        .collect()
}
