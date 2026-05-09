//cargo run --example example2
use anyhow::{Context, Result};
use polars::prelude::*;
use polars_excel_writer::PolarsExcelWriter;
use std::path::Path;

/// 将 TSV 文件转换为 Excel 文件
///
/// # 参数
/// - `input_path`: 输入的 TSV 文件路径（支持相对/绝对路径）
/// - `output_path`: 输出的 Excel 文件路径（.xlsx）
/// - `separator`: 分隔符，如 b'\t' 表示 TSV，b',' 表示 CSV
/// - `has_header`: 文件是否包含表头行
pub fn tsv_to_excel(
    input_path: impl AsRef<Path>,
    output_path: impl AsRef<Path>,
    separator: u8,
    has_header: bool,
) -> Result<()> {
    let input_path = input_path.as_ref();
    let output_path = output_path.as_ref();

    // 关键修复：将 Path 转换为有效的 UTF-8 字符串
    let input_path_str = input_path
        .to_str()
        .with_context(|| format!("路径包含非 UTF-8 字符: {:?}", input_path))?;

    // 1. 懒读取 TSV/CSV 文件并收集为 DataFrame
    let df = LazyCsvReader::new(input_path_str.into())
        .with_has_header(has_header)
        .with_separator(separator)
        .finish()
        .with_context(|| format!("读取 TSV 文件失败: {:?}", input_path))?
        .collect()
        .with_context(|| format!("收集数据失败: {:?}", input_path))?;

    // 2. 创建 Excel 写入器并写入数据
    let mut writer = PolarsExcelWriter::new();
    writer
        .write_dataframe(&df)
        .with_context(|| "写入 DataFrame 到 Excel 失败")?;

    // 3. 保存到指定路径
    writer
        .save(output_path)
        .with_context(|| format!("保存 Excel 文件失败: {:?}", output_path))?;

    Ok(())
}

fn main() -> anyhow::Result<()> {
    let current_dir = std::env::current_dir()?;
    let input_path = current_dir.join("xx.tsv");
    let output_path = current_dir.join("xx.xlsx");

    tsv_to_excel(&input_path, &output_path, b'\t', true)?;

    println!("成功转换：{:?} -> {:?}", input_path, output_path);
    Ok(())
}