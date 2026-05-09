//cargo run --example example3
use anyhow::{Context, Result};
use polars::prelude::*;
use rust_xlsxwriter::Workbook;
use std::path::Path;

/// 使用 Polars 读取分隔符文件，并通过 rust_xlsxwriter 写入 Excel
///
/// # 参数
/// - `input_path`: 输入文件路径（TSV、CSV 等）
/// - `output_path`: 输出 Excel 文件路径（.xlsx）
/// - `separator`:   字段分隔符（如 b'\t' 制表符、b',' 逗号）
/// - `has_header`:  文件是否包含表头行
pub fn read_delimited_to_excel(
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

    // 1. 使用 Polars 懒读取并收集为 DataFrame
    let df = LazyCsvReader::new(input_path_str.into())
        .with_has_header(has_header)
        .with_separator(separator)
        .finish()
        .with_context(|| format!("读取文件失败: {:?}", input_path))?
        .collect()
        .with_context(|| format!("收集数据失败: {:?}", input_path))?;

    let n_rows = df.height();
    let n_cols = df.width();
    if n_cols == 0 {
        anyhow::bail!("DataFrame 没有任何列，无法写入 Excel");
    }

    // 2. 创建 Excel 工作簿和工作表
    let mut workbook = Workbook::new();
    let worksheet = workbook.add_worksheet();

    // 3. 写入表头（第 0 行）
    let headers = df.get_column_names();
    for (col_idx, name) in headers.iter().enumerate() {
        worksheet
            .write(0, col_idx as u16, name.as_str())
            .with_context(|| format!("写入表头列 {} 失败", col_idx))?;
    }

    // 4. 逐列逐行写入数据（从第 1 行开始）
    for col_idx in 0..n_cols {
        let series = &df.columns()[col_idx]; // 获取当前列
        for row_idx in 0..n_rows {
            let cell_value = series
                .get(row_idx)
                .with_context(|| format!("读取第 {} 列第 {} 行数据失败", col_idx, row_idx))?;

            let excel_row = (row_idx + 1) as u32;
            let excel_col = col_idx as u16;

            // 根据类型选择写入方式
            match cell_value {
                AnyValue::Null => continue,
                AnyValue::String(s) =>{ worksheet.write(excel_row, excel_col, s)?;}
                AnyValue::Int64(v) => { worksheet.write(excel_row, excel_col, v)?;}
                AnyValue::UInt64(v) => { worksheet.write(excel_row, excel_col, v)?;}
                AnyValue::Float64(v) => { worksheet.write(excel_row, excel_col, v)?;}
                AnyValue::Boolean(v) => { worksheet.write(excel_row, excel_col, v)?;}
                // 其他类型（日期、时间等）转为字符串
                _ => {
                    worksheet.write(excel_row, excel_col, format!("{}", cell_value))?;
                }
            }

        }
    }

    // 5. 保存 Excel 文件
    workbook
        .save(output_path)
        .with_context(|| format!("保存 Excel 文件失败: {:?}", output_path))?;

    Ok(())
}

fn main() -> anyhow::Result<()> {
    let current_dir = std::env::current_dir()?;
    let input_path = current_dir.join("xx.tsv");
    let output_path = current_dir.join("xx.xlsx");

    read_delimited_to_excel(&input_path, &output_path, b'\t', true)?;

    println!("成功转换：{:?} -> {:?}", input_path, output_path);
    Ok(())
}