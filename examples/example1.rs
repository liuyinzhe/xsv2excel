use std::path::Path;
use std::fs::File;
use csv::ReaderBuilder;
use rust_xlsxwriter::Workbook;
use anyhow::{Context, Result};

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

fn main() -> anyhow::Result<()> {
    let current_dir = std::env::current_dir()?;
    let input_path = current_dir.join("xx.tsv");
    let output_path = current_dir.join("xx.xlsx");
    
    convert_to_excel(&input_path, &output_path, b'\t', true)?;
    println!("成功将 {:?} 转换为 {:?}", input_path.file_name().unwrap(), output_path);
    Ok(())
}