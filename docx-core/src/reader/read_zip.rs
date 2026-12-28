use std::io::{Cursor, Read};

use super::ReaderError;

pub fn read_zip(
    archive: &mut zip::read::ZipArchive<Cursor<&[u8]>>,
    name: &str,
) -> Result<Vec<u8>, ReaderError> {
    let p = name.to_owned();
    // Archives zipped on Windows keep '\' in paths, replace them to avoid zip error.
    let mut p = str::replace(&p, "\\", "/");
    if p.starts_with('/') {
        p.remove(0);
    }
    let mut xml = archive.by_name(&p)?;
    let mut data = vec![];
    xml.read_to_end(&mut data)
        .map_err(zip::result::ZipError::Io)?;
    const UTF8_BOM: &[u8] = b"\xef\xbb\xbf";
    if data.starts_with(UTF8_BOM) {
        data.drain(..UTF8_BOM.len());
    }
    Ok(data)
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::io::Write;
    use zip::{write::FileOptions, CompressionMethod, ZipArchive, ZipWriter};

    const PART: &str = "word/document.xml";

    fn archive_with_part(data: &[u8]) -> Vec<u8> {
        let mut zip = ZipWriter::new(Cursor::new(Vec::new()));
        let options = FileOptions::default().compression_method(CompressionMethod::Stored);
        zip.start_file(PART, options).unwrap();
        zip.write_all(data).unwrap();
        zip.finish().unwrap().into_inner()
    }

    #[test]
    fn reports_crc_failure_as_zip_error() {
        let mut bytes = archive_with_part(b"<document/>");
        let mut archive = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        let start = archive.by_name(PART).unwrap().data_start() as usize;
        bytes[start] ^= 1;
        let mut archive = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
        assert!(matches!(
            read_zip(&mut archive, PART),
            Err(ReaderError::ZipError(zip::result::ZipError::Io(_)))
        ));
    }

    #[test]
    fn strips_only_a_complete_utf8_bom() {
        for (data, expected) in [
            (b"".as_slice(), b"".as_slice()),
            (b"\xef", b"\xef"),
            (b"\xef\xbb", b"\xef\xbb"),
            (b"<doc/>", b"<doc/>"),
            (b"\xef\xbb\xbf<doc/>", b"<doc/>"),
        ] {
            let bytes = archive_with_part(data);
            let mut archive = ZipArchive::new(Cursor::new(bytes.as_slice())).unwrap();
            assert_eq!(read_zip(&mut archive, PART).unwrap(), expected);
        }
    }
}
