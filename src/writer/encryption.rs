//! Saving a workbook with a password to open, as Excel 2010 and later do.
//!
//! The zip package is encrypted whole with AES-256 in CBC mode, 4096 bytes
//! at a time, under a random key; the key is stored encrypted under one
//! derived from the password by 100,000 rounds of SHA-512 (MS-OFFCRYPTO
//! 2.3.4.10, "agile" encryption). An HMAC over the encrypted package lets
//! the reader tell a damaged file from a wrong password. Both go in a
//! compound file beside the `\x06DataSpaces` storage that says how.

use crate::error::{Error, Result};
use crate::model::protection::base64;
use crate::reader::encryption::{
    Hash, KEY_VALUE_BLOCK, SEGMENT, VERIFIER_HASH_BLOCK, VERIFIER_INPUT_BLOCK, fit,
};
use aes::cipher::{BlockCipherEncrypt, KeyInit};

/// The rounds of hashing Excel puts between the password and its key.
const SPIN_COUNT: u32 = 100_000;

/// Block keys of the HMAC's key and value (MS-OFFCRYPTO 2.3.4.14).
const HMAC_KEY_BLOCK: [u8; 8] = [0x5F, 0xB2, 0xAD, 0x01, 0x0C, 0xB9, 0xE1, 0xF6];
const HMAC_VALUE_BLOCK: [u8; 8] = [0xA0, 0x67, 0x7F, 0x02, 0xB2, 0x2C, 0x84, 0x33];

/// `package` - the bytes of an xlsx, xlsm or xlsb - encrypted with
/// `password`, as the compound file Excel opens by asking for it. The
/// readers of this crate open it with the same password.
///
/// ```
/// use excelerate::model::Spreadsheet;
/// use excelerate::progress::Options;
/// use excelerate::reader::detect::read_bytes_limited_with;
/// use excelerate::writer::{encryption::encrypt, xlsx::write_xlsx_to};
///
/// let mut zip = std::io::Cursor::new(Vec::new());
/// write_xlsx_to(&Spreadsheet::new(), &mut zip)?;
/// let locked = encrypt(zip.get_ref(), "secret")?;
/// let options = Options::new().password("secret");
/// let book = read_bytes_limited_with(&locked, None, u64::MAX, &options)?;
/// assert_eq!(book.sheets().len(), 1);
/// # Ok::<(), excelerate::Error>(())
/// ```
///
/// # Errors
/// [`Error::Encrypted`] when the system gives no random bytes for the keys.
pub fn encrypt(package: &[u8], password: &str) -> Result<Vec<u8>> {
    let random = |n: usize| {
        let mut bytes = vec![0u8; n];
        getrandom::fill(&mut bytes)
            .map_err(|e| Error::Encrypted(format!("no random bytes for the key: {e}")))?;
        Ok::<_, Error>(bytes)
    };
    let hash = Hash::Sha512;
    let (data_salt, key_salt) = (random(16)?, random(16)?);
    let secret = random(32)?;
    let verifier = random(16)?;
    let hmac_key = random(64)?;

    // The key each block key gives, from the password.
    let utf16: Vec<u8> = password.encode_utf16().flat_map(u16::to_le_bytes).collect();
    let mut h = hash.of(&[&key_salt, &utf16]);
    for i in 0..SPIN_COUNT {
        h = hash.of(&[&i.to_le_bytes(), &h]);
    }
    let key_for = |block: &[u8]| fit(hash.of(&[&h, block]), 32, 0x36);
    let input = cbc(&key_for(&VERIFIER_INPUT_BLOCK), &key_salt, &verifier)?;
    let value = cbc(
        &key_for(&VERIFIER_HASH_BLOCK),
        &key_salt,
        &hash.of(&[&verifier]),
    )?;
    let key_value = cbc(&key_for(&KEY_VALUE_BLOCK), &key_salt, &secret)?;

    // The package: its length, then each segment with an IV of its number.
    let mut stream = (package.len() as u64).to_le_bytes().to_vec();
    for (i, segment) in package.chunks(SEGMENT).enumerate() {
        let index = u32::try_from(i)
            .map_err(|_| Error::Encrypted("package too long to encrypt".to_owned()))?;
        let iv = fit(hash.of(&[&data_salt, &index.to_le_bytes()]), 16, 0x36);
        let mut padded = segment.to_vec();
        padded.resize(segment.len().div_ceil(16) * 16, 0);
        stream.extend(cbc(&secret, &iv, &padded)?);
    }
    let iv_of = |block: &[u8]| fit(hash.of(&[&data_salt, block]), 16, 0x36);
    let hmac_key_encrypted = cbc(&secret, &iv_of(&HMAC_KEY_BLOCK), &hmac_key)?;
    let hmac_value = cbc(
        &secret,
        &iv_of(&HMAC_VALUE_BLOCK),
        &hmac_sha512(&hmac_key, &stream),
    )?;

    let params = r#"saltSize="16" blockSize="16" keyBits="256" hashSize="64" cipherAlgorithm="AES" cipherChaining="ChainingModeCBC" hashAlgorithm="SHA512""#;
    let xml = format!(
        concat!(
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n",
            r#"<encryption xmlns="http://schemas.microsoft.com/office/2006/encryption" "#,
            r#"xmlns:p="http://schemas.microsoft.com/office/2006/keyEncryptor/password" "#,
            r#"xmlns:c="http://schemas.microsoft.com/office/2006/keyEncryptor/certificate">"#,
            r#"<keyData {params} saltValue="{data_salt}"/>"#,
            r#"<dataIntegrity encryptedHmacKey="{hmac_key}" encryptedHmacValue="{hmac_value}"/>"#,
            r#"<keyEncryptors><keyEncryptor uri="http://schemas.microsoft.com/office/2006/keyEncryptor/password">"#,
            r#"<p:encryptedKey spinCount="{spin}" {params} saltValue="{key_salt}" "#,
            r#"encryptedVerifierHashInput="{input}" encryptedVerifierHashValue="{value}" "#,
            r#"encryptedKeyValue="{key_value}"/></keyEncryptor></keyEncryptors></encryption>"#
        ),
        params = params,
        data_salt = base64(&data_salt),
        hmac_key = base64(&hmac_key_encrypted),
        hmac_value = base64(&hmac_value),
        spin = SPIN_COUNT,
        key_salt = base64(&key_salt),
        input = base64(&input),
        value = base64(&value),
        key_value = base64(&key_value),
    );
    // Version 4.4, the agile flag, then the descriptor.
    let mut info = vec![4, 0, 4, 0, 0x40, 0, 0, 0];
    info.extend_from_slice(xml.as_bytes());

    let (version, map, space, primary) = data_spaces();
    Ok(crate::writer::ole::compound(&[
        ("EncryptionInfo", &info),
        ("EncryptedPackage", &stream),
        ("\u{6}DataSpaces/Version", &version),
        ("\u{6}DataSpaces/DataSpaceMap", &map),
        (
            "\u{6}DataSpaces/DataSpaceInfo/StrongEncryptionDataSpace",
            &space,
        ),
        (
            "\u{6}DataSpaces/TransformInfo/StrongEncryptionTransform/\u{6}Primary",
            &primary,
        ),
    ]))
}

/// AES in CBC mode over whole blocks; the callers pad.
fn cbc(key: &[u8], iv: &[u8], data: &[u8]) -> Result<Vec<u8>> {
    let cipher =
        aes::Aes256::new_from_slice(key).map_err(|_| Error::Encrypted("key length".to_owned()))?;
    let mut previous: [u8; 16] = iv
        .get(..16)
        .and_then(|iv| iv.try_into().ok())
        .ok_or_else(|| Error::Encrypted("IV shorter than a block".to_owned()))?;
    let mut out = Vec::with_capacity(data.len());
    for chunk in data.chunks(16) {
        let mut block = [0u8; 16];
        for (b, (c, p)) in block.iter_mut().zip(chunk.iter().zip(previous)) {
            *b = c ^ p;
        }
        let mut block = block.into();
        cipher.encrypt_block(&mut block);
        previous = block.into();
        out.extend_from_slice(&previous);
    }
    Ok(out)
}

/// HMAC (RFC 2104) with SHA-512.
fn hmac_sha512(key: &[u8], message: &[u8]) -> Vec<u8> {
    let mut padded = key.to_vec();
    padded.resize(128, 0);
    let with = |byte: u8| padded.iter().map(|k| k ^ byte).collect::<Vec<u8>>();
    let inner = Hash::Sha512.of(&[&with(0x36), message]);
    Hash::Sha512.of(&[&with(0x5C), &inner])
}

/// A length-prefixed UTF-16 string padded to four bytes (MS-OFFCRYPTO
/// 2.1.2, `UNICODE-LP-P4`).
fn lp_p4(text: &str) -> Vec<u8> {
    let units: Vec<u8> = text.encode_utf16().flat_map(u16::to_le_bytes).collect();
    let mut out = u32::try_from(units.len())
        .unwrap_or(0)
        .to_le_bytes()
        .to_vec();
    out.extend(units);
    out.resize(out.len().div_ceil(4) * 4, 0);
    out
}

fn u32s(values: &[u32]) -> Vec<u8> {
    values.iter().flat_map(|v| v.to_le_bytes()).collect()
}

/// The four streams of `\x06DataSpaces` saying the package is encrypted
/// (MS-OFFCRYPTO 2.1.5 to 2.1.8): the version, the map from
/// `EncryptedPackage` to the strong encryption data space, the data space
/// naming its transform, and the transform.
fn data_spaces() -> (Vec<u8>, Vec<u8>, Vec<u8>, Vec<u8>) {
    // Reader, updater and writer versions, each 1.0.
    let versions = u32s(&[1, 1, 1]);
    let mut version = lp_p4("Microsoft.Container.DataSpaces");
    version.extend(&versions);

    let mut entry = u32s(&[1, 0]);
    entry.extend(lp_p4("EncryptedPackage"));
    entry.extend(lp_p4("StrongEncryptionDataSpace"));
    let mut map = u32s(&[8, 1, u32::try_from(entry.len() + 4).unwrap_or(0)]);
    map.extend(entry);

    let mut space = u32s(&[8, 1]);
    space.extend(lp_p4("StrongEncryptionTransform"));

    let id = lp_p4("{FF9A3F03-56EF-4613-BDD5-5A41C1D07246}");
    let mut primary = u32s(&[u32::try_from(8 + id.len()).unwrap_or(0), 1]);
    primary.extend(id);
    primary.extend(lp_p4("Microsoft.Container.EncryptionTransform"));
    primary.extend(&versions);
    // No encryption name, block size or cipher mode; reserved 4.
    primary.extend(u32s(&[0, 0, 0, 4]));
    (version, map, space, primary)
}

#[cfg(test)]
mod tests {
    use super::{data_spaces, hmac_sha512};

    fn hex(text: &str) -> Vec<u8> {
        (0..text.len())
            .step_by(2)
            .map(|i| u8::from_str_radix(&text[i..i + 2], 16).unwrap_or(0))
            .collect()
    }

    /// The streams as Office writes them, byte for byte.
    #[test]
    fn the_data_spaces_are_the_ones_office_writes() {
        let (version, map, space, primary) = data_spaces();
        assert_eq!(
            version,
            hex(
                "3c0000004d006900630072006f0073006f00660074002e0043006f006e007400610069006e00650072002e004400610074006100530070006100630065007300010000000100000001000000"
            )
        );
        assert_eq!(
            map,
            hex(
                "08000000010000006800000001000000000000002000000045006e0063007200790070007400650064005000610063006b00610067006500320000005300740072006f006e00670045006e006300720079007000740069006f006e004400610074006100530070006100630065000000"
            )
        );
        assert_eq!(
            space,
            hex(
                "0800000001000000320000005300740072006f006e00670045006e006300720079007000740069006f006e005400720061006e00730066006f0072006d000000"
            )
        );
        assert_eq!(
            primary,
            hex(
                "58000000010000004c0000007b00460046003900410033004600300033002d0035003600450046002d0034003600310033002d0042004400440035002d003500410034003100430031004400300037003200340036007d004e0000004d006900630072006f0073006f00660074002e0043006f006e007400610069006e00650072002e0045006e006300720079007000740069006f006e005400720061006e00730066006f0072006d00000001000000010000000100000000000000000000000000000004000000"
            )
        );
    }

    /// RFC 4231, test case 2.
    #[test]
    fn hmac_matches_the_rfc() {
        let mac = hmac_sha512(b"Jefe", b"what do ya want for nothing?");
        assert_eq!(
            mac,
            hex(
                "164b7a7bfcf819e2e395fbe73b56e0a387bd64222e831fd610270cd7ea2505549758bf75c05a994a6d034f65f8f0e6fdcaeab1a34d4a6b4b636e070a38bce737"
            )
        );
    }
}
