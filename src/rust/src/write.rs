use crate::{external_pointer_addr, to_r_error};
use arrow_array::cast::AsArray;
use arrow_array::ffi_stream::{ArrowArrayStreamReader, FFI_ArrowArrayStream};
use arrow_array::types::{
    Date32Type, Date64Type, Decimal128Type, Decimal256Type, DurationMicrosecondType,
    DurationMillisecondType, DurationNanosecondType, DurationSecondType, Float16Type, Float32Type,
    Float64Type, Int16Type, Int32Type, Int64Type, Int8Type, Time32MillisecondType,
    Time32SecondType, Time64MicrosecondType, Time64NanosecondType, TimestampMicrosecondType,
    TimestampMillisecondType, TimestampNanosecondType, TimestampSecondType, UInt16Type, UInt32Type,
    UInt64Type, UInt8Type,
};
use arrow_array::{Array, ArrayRef, ArrowPrimitiveType, PrimitiveArray, RecordBatchReader};
use arrow_schema::{DataType, TimeUnit};
use chrono::DateTime;
use extendr_api::prelude::*;
use rust_xlsxwriter::{ColNum, ExcelDateTime, Format, RowNum, Workbook, Worksheet, XlsxError};

/// Excel has 1,048,576 rows; the header uses the first one.
const MAX_DATA_ROWS: usize = 1_048_575;
const MAX_COLUMNS: usize = 16_384;
/// A double holds every integer up to 2^53 exactly.
const MAX_EXACT_INTEGER: u64 = 1 << 53;
const SECONDS_PER_DAY: f64 = 86_400.0;
/// Excel serial number of 1970-01-01 in the 1900 date system.
const UNIX_EPOCH_SERIAL: f64 = 25_569.0;
/// Excel counts a 1900-02-29 that never existed, so serial numbers from
/// 1900-03-01 (61) on are one day ahead of a count from 1899-12-30.
const FIRST_SERIAL_AFTER_LEAP_BUG: f64 = 61.0;
/// 1900-01-01 is serial 1 and 10000-01-01 would be serial 2,958,466.
const MIN_SERIAL: f64 = 1.0;
const END_SERIAL: f64 = 2_958_466.0;
/// Autofit reads the header and the first 1,000 data rows.
const AUTOFIT_MAX_ROW: RowNum = 1_000;
/// About 55 characters of the default font.
const AUTOFIT_MAX_WIDTH_PIXELS: u32 = 400;

struct Formats {
    header: Format,
    date: Format,
    datetime: Format,
    time: Format,
    duration: Format,
}

impl Formats {
    fn new() -> Self {
        Formats {
            header: Format::new().set_bold(),
            date: Format::new().set_num_format("yyyy-mm-dd"),
            datetime: Format::new().set_num_format("yyyy-mm-dd hh:mm:ss"),
            time: Format::new().set_num_format("hh:mm:ss"),
            duration: Format::new().set_num_format("[h]:mm:ss"),
        }
    }
}

/// Facts about one column that become warnings after the write.
#[derive(Default)]
struct ColumnNotes {
    inexact_integers: bool,
    dates_out_of_range: bool,
}

/// Writes each Arrow C stream in `streams` to a worksheet named by the same
/// position in `sheet_names`, and returns `list(bytes = <raw>, warnings = <chr>)`.
#[extendr]
fn write_excel_raw(streams: List, sheet_names: Strings) -> Result<List> {
    if streams.len() != sheet_names.len() {
        return Err(Error::Other(
            "`streams` and `sheet_names` must have the same length".to_string(),
        ));
    }

    // Take ownership of every stream before writing, so that an error in one
    // worksheet still releases the streams of the others.
    let mut readers = Vec::with_capacity(streams.len());
    for stream in streams.values() {
        let ptr = external_pointer_addr::<FFI_ArrowArrayStream>(&stream)?;
        readers.push(unsafe { ArrowArrayStreamReader::from_raw(ptr) }.map_err(to_r_error)?);
    }

    let formats = Formats::new();
    let mut workbook = Workbook::new();
    let mut warnings = Vec::new();
    for (reader, name) in readers.into_iter().zip(sheet_names.iter()) {
        let worksheet = workbook.add_worksheet();
        write_sheet(worksheet, name.as_str(), reader, &formats, &mut warnings)?;
    }

    let bytes = workbook
        .save_to_buffer()
        .map_err(|err| Error::Other(format!("could not save the workbook: {err}")))?;
    Ok(list!(bytes = Raw::from_bytes(&bytes), warnings = warnings))
}

fn write_sheet(
    worksheet: &mut Worksheet,
    sheet: &str,
    reader: ArrowArrayStreamReader,
    formats: &Formats,
    warnings: &mut Vec<String>,
) -> Result<()> {
    worksheet
        .set_name(sheet)
        .map_err(|err| Error::Other(format!("invalid sheet name `{sheet}`: {err}")))?;
    worksheet
        .set_nan_value("NaN")
        .set_infinity_value("Inf")
        .set_neg_infinity_value("-Inf");

    let schema = reader.schema();
    let fields = schema.fields();
    if fields.len() > MAX_COLUMNS {
        return Err(Error::Other(format!(
            "Sheet `{sheet}` has {} columns, but Excel allows at most {MAX_COLUMNS}.",
            fields.len()
        )));
    }
    for field in fields.iter() {
        if !is_supported(field.data_type()) {
            return Err(Error::Other(format!(
                "write_excel() cannot write column `{}` of sheet `{sheet}` with type {}. \
                 Convert it to character, numeric, logical, or a date first.",
                field.name(),
                field.data_type()
            )));
        }
    }

    for (col, field) in fields.iter().enumerate() {
        worksheet
            .write_string_with_format(0, col as ColNum, field.name(), &formats.header)
            .map_err(|err| cell_error(sheet, field.name(), 0, err))?;
    }

    let mut notes: Vec<ColumnNotes> = fields.iter().map(|_| ColumnNotes::default()).collect();
    let mut rows_written = 0_usize;
    for batch in reader {
        let batch = batch.map_err(to_r_error)?;
        if rows_written + batch.num_rows() > MAX_DATA_ROWS {
            return Err(Error::Other(format!(
                "Sheet `{sheet}` has more than {MAX_DATA_ROWS} data rows, \
                 but Excel allows at most 1,048,576 rows including the header row."
            )));
        }
        // Row 0 is the header row.
        let first_row = rows_written as RowNum + 1;
        for (col, values) in batch.columns().iter().enumerate() {
            write_column(
                worksheet,
                values,
                first_row,
                col as ColNum,
                formats,
                &mut notes[col],
            )
            .map_err(|(row, err)| cell_error(sheet, fields[col].name(), row, err))?;
        }
        rows_written += batch.num_rows();
    }

    if !fields.is_empty() {
        worksheet
            .set_freeze_panes(1, 0)
            .map_err(|err| Error::Other(err.to_string()))?;
    }
    worksheet
        .set_autofit_max_row(AUTOFIT_MAX_ROW)
        .set_autofit_max_width(AUTOFIT_MAX_WIDTH_PIXELS)
        .autofit();

    for (field, note) in fields.iter().zip(notes) {
        if note.inexact_integers {
            warnings.push(format!(
                "Column `{}` of sheet `{sheet}` has integers larger than 2^53 \
                 (9,007,199,254,740,992) in absolute value. Excel stores numbers as \
                 doubles, so these values lost precision. Convert the column to \
                 character to keep every digit.",
                field.name()
            ));
        }
        if note.dates_out_of_range {
            warnings.push(format!(
                "Column `{}` of sheet `{sheet}` has dates outside the Excel range \
                 1900-01-01 to 9999-12-31. write_excel() wrote them as ISO 8601 text.",
                field.name()
            ));
        }
    }

    Ok(())
}

fn cell_error(sheet: &str, column: &str, row: RowNum, err: XlsxError) -> Error {
    let detail = match err {
        XlsxError::MaxStringLengthExceeded => {
            "the text is longer than 32,767 characters, the Excel limit for one cell".to_string()
        }
        other => other.to_string(),
    };
    // Excel row numbers start at 1, and row 1 is the header row.
    Error::Other(format!(
        "Could not write sheet `{sheet}`, column `{column}`, Excel row {}: {detail}.",
        row + 1
    ))
}

fn is_supported(data_type: &DataType) -> bool {
    match data_type {
        DataType::Null
        | DataType::Boolean
        | DataType::Int8
        | DataType::Int16
        | DataType::Int32
        | DataType::Int64
        | DataType::UInt8
        | DataType::UInt16
        | DataType::UInt32
        | DataType::UInt64
        | DataType::Float16
        | DataType::Float32
        | DataType::Float64
        | DataType::Decimal128(_, _)
        | DataType::Decimal256(_, _)
        | DataType::Utf8
        | DataType::LargeUtf8
        | DataType::Utf8View
        | DataType::Date32
        | DataType::Date64
        | DataType::Timestamp(_, _)
        | DataType::Time32(_)
        | DataType::Time64(_)
        | DataType::Duration(_) => true,
        DataType::Dictionary(_, values) => matches!(
            values.as_ref(),
            DataType::Utf8 | DataType::LargeUtf8 | DataType::Utf8View
        ),
        _ => false,
    }
}

/// A failed cell write, with the worksheet row of the cell.
type CellResult = std::result::Result<(), (RowNum, XlsxError)>;

fn write_column(
    worksheet: &mut Worksheet,
    values: &ArrayRef,
    first_row: RowNum,
    col: ColNum,
    formats: &Formats,
    notes: &mut ColumnNotes,
) -> CellResult {
    match values.data_type() {
        DataType::Null => Ok(()),
        DataType::Boolean => {
            let values = values.as_boolean();
            for i in 0..values.len() {
                if values.is_valid(i) {
                    let row = first_row + i as RowNum;
                    worksheet
                        .write_boolean(row, col, values.value(i))
                        .map_err(|err| (row, err))?;
                }
            }
            Ok(())
        }
        DataType::Int8 => write_numbers::<Int8Type>(worksheet, values, first_row, col, f64::from),
        DataType::Int16 => write_numbers::<Int16Type>(worksheet, values, first_row, col, f64::from),
        DataType::Int32 => write_numbers::<Int32Type>(worksheet, values, first_row, col, f64::from),
        DataType::Int64 => {
            let typed = values.as_primitive::<Int64Type>();
            notes.inexact_integers |= typed
                .iter()
                .flatten()
                .any(|value| value.unsigned_abs() > MAX_EXACT_INTEGER);
            write_numbers::<Int64Type>(worksheet, values, first_row, col, |v| v as f64)
        }
        DataType::UInt8 => write_numbers::<UInt8Type>(worksheet, values, first_row, col, f64::from),
        DataType::UInt16 => {
            write_numbers::<UInt16Type>(worksheet, values, first_row, col, f64::from)
        }
        DataType::UInt32 => {
            write_numbers::<UInt32Type>(worksheet, values, first_row, col, f64::from)
        }
        DataType::UInt64 => {
            let typed = values.as_primitive::<UInt64Type>();
            notes.inexact_integers |= typed
                .iter()
                .flatten()
                .any(|value| value > MAX_EXACT_INTEGER);
            write_numbers::<UInt64Type>(worksheet, values, first_row, col, |v| v as f64)
        }
        DataType::Float16 => {
            write_numbers::<Float16Type>(worksheet, values, first_row, col, f64::from)
        }
        DataType::Float32 => {
            write_numbers::<Float32Type>(worksheet, values, first_row, col, f64::from)
        }
        DataType::Float64 => write_numbers::<Float64Type>(worksheet, values, first_row, col, |v| v),
        DataType::Decimal128(_, _) => {
            let typed = values.as_primitive::<Decimal128Type>();
            write_decimals(worksheet, typed.len(), first_row, col, |i| {
                typed.is_valid(i).then(|| typed.value_as_string(i))
            })
        }
        DataType::Decimal256(_, _) => {
            let typed = values.as_primitive::<Decimal256Type>();
            write_decimals(worksheet, typed.len(), first_row, col, |i| {
                typed.is_valid(i).then(|| typed.value_as_string(i))
            })
        }
        DataType::Utf8 => {
            let typed = values.as_string::<i32>();
            write_strings(worksheet, first_row, col, typed.len(), |i| {
                typed.is_valid(i).then(|| typed.value(i))
            })
        }
        DataType::LargeUtf8 => {
            let typed = values.as_string::<i64>();
            write_strings(worksheet, first_row, col, typed.len(), |i| {
                typed.is_valid(i).then(|| typed.value(i))
            })
        }
        DataType::Utf8View => {
            let typed = values.as_string_view();
            write_strings(worksheet, first_row, col, typed.len(), |i| {
                typed.is_valid(i).then(|| typed.value(i))
            })
        }
        DataType::Dictionary(_, _) => {
            let dictionary = values.as_any_dictionary();
            let keys = dictionary.normalized_keys();
            let levels = dictionary.values();
            let level = |key: usize| -> Option<&str> {
                if levels.is_null(key) {
                    return None;
                }
                match levels.data_type() {
                    DataType::Utf8 => Some(levels.as_string::<i32>().value(key)),
                    DataType::LargeUtf8 => Some(levels.as_string::<i64>().value(key)),
                    DataType::Utf8View => Some(levels.as_string_view().value(key)),
                    _ => None,
                }
            };
            write_strings(worksheet, first_row, col, keys.len(), |i| {
                if dictionary.is_null(i) {
                    None
                } else {
                    level(keys[i])
                }
            })
        }
        DataType::Date32 => {
            let typed = values.as_primitive::<Date32Type>();
            write_datetimes(
                worksheet,
                typed.len(),
                first_row,
                col,
                &formats.date,
                true,
                notes,
                |i| {
                    typed
                        .is_valid(i)
                        .then(|| f64::from(typed.value(i)) * SECONDS_PER_DAY)
                },
            )
        }
        DataType::Date64 => {
            let typed = values.as_primitive::<Date64Type>();
            write_datetimes(
                worksheet,
                typed.len(),
                first_row,
                col,
                &formats.date,
                true,
                notes,
                |i| typed.is_valid(i).then(|| typed.value(i) as f64 / 1e3),
            )
        }
        DataType::Timestamp(unit, _) => {
            let seconds = seconds_of(values, unit);
            write_datetimes(
                worksheet,
                seconds.len(),
                first_row,
                col,
                &formats.datetime,
                false,
                notes,
                |i| seconds[i],
            )
        }
        DataType::Time32(unit) | DataType::Time64(unit) | DataType::Duration(unit) => {
            let format = if matches!(values.data_type(), DataType::Duration(_)) {
                &formats.duration
            } else {
                &formats.time
            };
            let seconds = seconds_of(values, unit);
            for (i, value) in seconds.iter().enumerate() {
                if let Some(value) = value {
                    let row = first_row + i as RowNum;
                    worksheet
                        .write_number_with_format(row, col, value / SECONDS_PER_DAY, format)
                        .map_err(|err| (row, err))?;
                }
            }
            Ok(())
        }
        // is_supported() rejects every other type before any cell is written.
        _ => Ok(()),
    }
}

fn write_numbers<T>(
    worksheet: &mut Worksheet,
    values: &ArrayRef,
    first_row: RowNum,
    col: ColNum,
    to_f64: impl Fn(T::Native) -> f64,
) -> CellResult
where
    T: ArrowPrimitiveType,
{
    let typed: &PrimitiveArray<T> = values.as_primitive::<T>();
    for (i, value) in typed.iter().enumerate() {
        if let Some(value) = value {
            let row = first_row + i as RowNum;
            worksheet
                .write_number(row, col, to_f64(value))
                .map_err(|err| (row, err))?;
        }
    }
    Ok(())
}

fn write_decimals(
    worksheet: &mut Worksheet,
    len: usize,
    first_row: RowNum,
    col: ColNum,
    value: impl Fn(usize) -> Option<String>,
) -> CellResult {
    for i in 0..len {
        if let Some(text) = value(i) {
            let row = first_row + i as RowNum;
            // A decimal's text form always parses as a float.
            let number = text.parse::<f64>().unwrap_or(f64::NAN);
            worksheet
                .write_number(row, col, number)
                .map_err(|err| (row, err))?;
        }
    }
    Ok(())
}

fn write_strings<'a>(
    worksheet: &mut Worksheet,
    first_row: RowNum,
    col: ColNum,
    len: usize,
    value: impl Fn(usize) -> Option<&'a str>,
) -> CellResult {
    for i in 0..len {
        if let Some(text) = value(i) {
            let row = first_row + i as RowNum;
            worksheet
                .write_string(row, col, text)
                .map_err(|err| (row, err))?;
        }
    }
    Ok(())
}

/// Converts the values of a timestamp, time, or duration column to seconds. A
/// null stays `None`. Any other column type gives only `None` values.
fn seconds_of(values: &ArrayRef, unit: &TimeUnit) -> Vec<Option<f64>> {
    let per_second = match unit {
        TimeUnit::Second => 1.0,
        TimeUnit::Millisecond => 1e3,
        TimeUnit::Microsecond => 1e6,
        TimeUnit::Nanosecond => 1e9,
    };
    fn scale<T: ArrowPrimitiveType>(values: &ArrayRef, per_second: f64) -> Vec<Option<f64>>
    where
        T::Native: Into<i64>,
    {
        values
            .as_primitive::<T>()
            .iter()
            .map(|value| value.map(|value| value.into() as f64 / per_second))
            .collect()
    }
    match (values.data_type(), unit) {
        (DataType::Timestamp(_, _), TimeUnit::Second) => {
            scale::<TimestampSecondType>(values, per_second)
        }
        (DataType::Timestamp(_, _), TimeUnit::Millisecond) => {
            scale::<TimestampMillisecondType>(values, per_second)
        }
        (DataType::Timestamp(_, _), TimeUnit::Microsecond) => {
            scale::<TimestampMicrosecondType>(values, per_second)
        }
        (DataType::Timestamp(_, _), TimeUnit::Nanosecond) => {
            scale::<TimestampNanosecondType>(values, per_second)
        }
        (DataType::Time32(_), TimeUnit::Second) => scale::<Time32SecondType>(values, per_second),
        (DataType::Time32(_), TimeUnit::Millisecond) => {
            scale::<Time32MillisecondType>(values, per_second)
        }
        (DataType::Time64(_), TimeUnit::Microsecond) => {
            scale::<Time64MicrosecondType>(values, per_second)
        }
        (DataType::Time64(_), TimeUnit::Nanosecond) => {
            scale::<Time64NanosecondType>(values, per_second)
        }
        (DataType::Duration(_), TimeUnit::Second) => {
            scale::<DurationSecondType>(values, per_second)
        }
        (DataType::Duration(_), TimeUnit::Millisecond) => {
            scale::<DurationMillisecondType>(values, per_second)
        }
        (DataType::Duration(_), TimeUnit::Microsecond) => {
            scale::<DurationMicrosecondType>(values, per_second)
        }
        (DataType::Duration(_), TimeUnit::Nanosecond) => {
            scale::<DurationNanosecondType>(values, per_second)
        }
        _ => vec![None; values.len()],
    }
}

#[allow(clippy::too_many_arguments)]
fn write_datetimes(
    worksheet: &mut Worksheet,
    len: usize,
    first_row: RowNum,
    col: ColNum,
    format: &Format,
    date_only: bool,
    notes: &mut ColumnNotes,
    unix_seconds: impl Fn(usize) -> Option<f64>,
) -> CellResult {
    for i in 0..len {
        let Some(seconds) = unix_seconds(i) else {
            continue;
        };
        let row = first_row + i as RowNum;
        match excel_serial(seconds) {
            Some(serial) => {
                let datetime =
                    ExcelDateTime::from_serial_datetime(serial).map_err(|err| (row, err))?;
                worksheet
                    .write_datetime_with_format(row, col, datetime, format)
                    .map_err(|err| (row, err))?;
            }
            None => {
                notes.dates_out_of_range = true;
                worksheet
                    .write_string(row, col, iso_8601(seconds, date_only))
                    .map_err(|err| (row, err))?;
            }
        }
    }
    Ok(())
}

/// Converts seconds since 1970-01-01 to an Excel serial number, or `None` when
/// the date is outside 1900-01-01 to 9999-12-31.
fn excel_serial(unix_seconds: f64) -> Option<f64> {
    let mut serial = unix_seconds / SECONDS_PER_DAY + UNIX_EPOCH_SERIAL;
    if serial < FIRST_SERIAL_AFTER_LEAP_BUG {
        serial -= 1.0;
    }
    (MIN_SERIAL..END_SERIAL).contains(&serial).then_some(serial)
}

fn iso_8601(unix_seconds: f64, date_only: bool) -> String {
    let whole = unix_seconds.floor();
    let nanos = ((unix_seconds - whole) * 1e9).round().min(999_999_999.0) as u32;
    match DateTime::from_timestamp(whole as i64, nanos) {
        Some(datetime) if date_only => datetime.format("%Y-%m-%d").to_string(),
        Some(datetime) => datetime.format("%Y-%m-%dT%H:%M:%S%.f").to_string(),
        None => unix_seconds.to_string(),
    }
}

extendr_module! {
    mod write;
    fn write_excel_raw;
}
