// xsv2excel
// cargo add  clap --features derive
// cargo add  anyhow
// cargo add  csv
// cargo add rust_xlsxwriter
// cargo add polars -F lazy,csv,fmt
// cargo add polars_excel_writer
// cargo add walkdir
// cargo add rayon

use std::path::{Path, PathBuf};
use anyhow::{Context, Result};
use walkdir::WalkDir;

/// 递归遍历指定目录，收集扩展名匹配的所有文件的绝对路径
fn find_matching_files(dir: &Path, target_exts: &[&str]) -> Result<Vec<PathBuf>> {
    let mut files = Vec::new();

    let walker = WalkDir::new(dir)
        .follow_links(true)
        .into_iter()
        .filter_map(|e| e.ok()); // 忽略不可读的条目

    for entry in walker {
        // 只处理普通文件
        if !entry.file_type().is_file() {
            continue;
        }

        let path = entry.path();

        // 检查扩展名
        if let Some(ext) = path.extension() {
            let ext = ext.to_str().unwrap_or("").to_lowercase();
            if target_exts.contains(&ext.as_str()) {
                // 转换为绝对路径
                match path.canonicalize() {
                    Ok(abs) => files.push(abs),
                    Err(e) => eprintln!(
                        "警告: 无法解析路径 {}，已跳过 ({})",
                        path.display(),
                        e
                    ),
                }
            }
        }
    }
    
    if !dir.is_dir() {
        return Err(anyhow::anyhow!("目录不存在或不是目录: {}", dir.display()));
    }

    Ok(files)
}


use polars::prelude::*;
use polars_excel_writer::PolarsExcelWriter;
// https://docs.rs/polars_excel_writer/latest/polars_excel_writer/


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

use rust_xlsxwriter::Workbook;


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


use std::fs::File;
use csv::ReaderBuilder;

//cargo run --example example1

/// 将 TSV/CSV 文件转换为 Excel (.xlsx) 文件。
/// 
/// # 参数
/// - `input_path`: 输入文件路径（支持 TSV 或 CSV，取决于分隔符）
/// - `output_path`: 输出 Excel 文件路径
/// - `delimiter`: 分隔符，例如 b'\t' 用于 TSV，b',' 用于 CSV
/// - `has_headers`: 文件是否包含表头行。如果为 true，第一行作为表头写入 Excel 的第一行；否则将数据从第0行开始写入，没有单独的表头行。
/// 
/// # 返回
/// - `Ok(())` 表示成功
/// - `Err` 包含错误信息
pub fn convert_to_excel(
    input_path: &Path,
    output_path: &Path,
    delimiter: u8,
    has_headers: bool,
) -> Result<()> {
    // 打开输入文件
    let file = File::open(input_path)
        .with_context(|| format!("无法打开输入文件: {:?}", input_path))?;
    
    // 构建 CSV reader
    let mut csv_reader = ReaderBuilder::new()
        .delimiter(delimiter)
        .has_headers(has_headers)
        .from_reader(file);
    
    // 获取表头（如果 has_headers=true，则取 headers(); 否则表头为空）
    let headers: Vec<String> = if has_headers {
        let headers_record = csv_reader.headers()
            .with_context(|| "读取表头失败")?;
        headers_record.iter().map(|s| s.to_string()).collect()
    } else {
        Vec::new()
    };
    
    // 收集所有数据行
    let mut rows: Vec<Vec<String>> = Vec::new();
    for result in csv_reader.records() {
        let record = result.with_context(|| "读取记录失败")?;
        let fields: Vec<String> = record.iter().map(|s| s.to_string()).collect();
        rows.push(fields);
    }
    
    if rows.is_empty() && headers.is_empty() {
        anyhow::bail!("输入文件没有任何数据");
    }
    
    // 创建 Excel 工作簿
    let mut workbook = Workbook::new();
    let worksheet = workbook.add_worksheet();
    
    // 写入表头（如果有）
    let start_row = if !headers.is_empty() {
        for (col_idx, header) in headers.iter().enumerate() {
            worksheet.write(0, col_idx as u16, header.as_str())
                .with_context(|| format!("写入表头列 {} 失败", col_idx))?;
        }
        1 // 数据从第 1 行开始
    } else {
        0 // 没有表头，数据从第 0 行开始
    };
    
    // 写入数据行
    for (row_idx, row) in rows.iter().enumerate() {
        for (col_idx, field) in row.iter().enumerate() {
            worksheet.write((start_row + row_idx) as u32, col_idx as u16, field.as_str())
                .with_context(|| format!("写入第 {} 行第 {} 列失败", row_idx, col_idx))?;
        }
    }
    
    // 保存文件
    workbook.save(output_path)
        .with_context(|| format!("保存 Excel 文件失败: {:?}", output_path))?;
    
    Ok(())
}

use rayon::prelude::*; 

fn main() -> Result<()> {
    let target_exts = ["csv", "tsv", "xls"];
    let files = find_matching_files(Path::new("."), &target_exts)
        .context("搜索匹配文件时发生错误")?;

    println!("找到 {} 个匹配文件：", files.len());
    // for f in &files {
    files.par_iter()                     // 并行迭代器
        .try_for_each(|f| -> Result<()> { // 若任一线程出错，立即停止并返回错误
            let output_path = f.with_extension("xlsx");
            // tsv_to_excel(&f, &output_path, b'\t', true)?;
            read_delimited_to_excel(&f, &output_path, b'\t', true)?;
            // convert_to_excel(&f, &output_path, b'\t', true)?;
            println!("成功将 {:?} 转换为 {:?}", &f.file_name().unwrap(), output_path);
            println!("{:?}", f.display());

            Ok(())
        })?;
    Ok(())
}