use thiserror::Error;

pub type Result<T> = std::result::Result<T, OxlError>;

#[derive(Debug, Error)]
pub enum OxlError {
    #[error("I/O error: {0}")] Io(#[from] std::io::Error), #[error("ZIP archive error: {0}")] Zip(#[from] zip::result::ZipError), #[error("XML error: {0}")]
    Xml(String), #[error("Invalid OPC package: {0}")] Package(String), #[error("Not found: {0}")] NotFound(String), #[error("Duplicate key match: {0}")]
    DuplicateKey(String), #[error("Invalid Excel reference: {0}")] InvalidRef(String), #[error("Unsupported feature: {0}")] Unsupported(String),
    #[error("Validation error: {0}")] Validation(String)
}
