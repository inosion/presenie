use thiserror::Error;

#[derive(Debug, Error)]
pub enum Error {
    #[error("not a valid .pptx package: {0}")]
    Package(String),
    #[error("zip error: {0}")]
    Zip(#[from] zip::result::ZipError),
    #[error("io error: {0}")]
    Io(#[from] std::io::Error),
    #[error("xml error: {0}")]
    Xml(String),
    #[error("data error: {0}")]
    Data(String),
    #[error("invalid JSONPath `{path}`: {message}")]
    JsonPath { path: String, message: String },
    #[error("template error: {0}")]
    Template(String),
    #[error("image error: {0}")]
    Image(String),
}

pub type Result<T> = std::result::Result<T, Error>;
