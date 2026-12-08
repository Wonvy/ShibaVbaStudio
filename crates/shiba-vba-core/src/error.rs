use thiserror::Error;

#[derive(Debug, Error)]
pub enum ShibaError {
    #[error("I/O error: {0}")]
    Io(#[from] std::io::Error),

    #[error("ZIP/OOXML error: {0}")]
    Zip(#[from] zip::result::ZipError),

    #[error("JSON error: {0}")]
    Json(#[from] serde_json::Error),

    #[error("Invalid binary format: {0}")]
    InvalidFormat(String),

    #[error("VBA project is password protected: {0}")]
    PasswordProtected(String),

    #[error("Component not found: {0}")]
    NotFound(String),

    #[error("Validation error: {0}")]
    Validation(String),

    #[error("Build error: {0}")]
    Build(String),
}

pub type Result<T> = std::result::Result<T, ShibaError>;
