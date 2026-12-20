use std::fmt;
use std::path::PathBuf;

#[derive(Debug)]
pub enum ProcessError {
    InvalidPath {
        path: PathBuf,
        reason: String,
    },
    NoInput {
        pattern: String,
    },
    Structure {
        file: String,
        sheet: String,
        detail: String,
    },
    Data {
        file: String,
        sheet: String,
        row: u32,
        field: String,
        value: String,
        detail: String,
    },
    Read(String),
    Io(std::io::Error),
}

impl fmt::Display for ProcessError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::InvalidPath { path, reason } => {
                write!(f, "路径无效：{}（{reason}）", path.display())
            }
            Self::NoInput { pattern } => write!(f, "未找到符合规则的源文件：{pattern}"),
            Self::Structure {
                file,
                sheet,
                detail,
            } => write!(f, "{file} / {sheet}：结构异常：{detail}"),
            Self::Data {
                file,
                sheet,
                row,
                field,
                value,
                detail,
            } => write!(
                f,
                "{file} / {sheet} 第{row}行 [{field}]：数据异常，原值“{value}”：{detail}"
            ),
            Self::Read(message) => write!(f, "读取失败：{message}"),
            Self::Io(error) => write!(f, "写入或发布失败：{error}"),
        }
    }
}

impl std::error::Error for ProcessError {
    fn source(&self) -> Option<&(dyn std::error::Error + 'static)> {
        match self {
            Self::Io(error) => Some(error),
            _ => None,
        }
    }
}

impl From<std::io::Error> for ProcessError {
    fn from(error: std::io::Error) -> Self {
        Self::Io(error)
    }
}
