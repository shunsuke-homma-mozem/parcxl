# ==============================================================================
# 1. Internal Validation & Utilities
# ==============================================================================

#' Validate File Extension
#'
#' Checks if the input file path has a valid .xlsx extension.
#'
#' @param file_path Character scalar. Path to the file.
#' @return Invisible NULL. Throws an error if invalid.
#' @keywords internal
validate_xlsx_ext <- function(file_path) {
  ext <- tolower(tools::file_ext(file_path))
  if (ext != "xlsx") {
    stop(sprintf("Error: '%s' is not a valid .xlsx file. This package only supports .xlsx format.", basename(file_path)), call. = FALSE)
  }
}

#' Escape Special Characters for XML Text and Attributes
#'
#' Manually encodes XML standard entities to prevent breaking the XML structure.
#'
#' @param string Character vector to be escaped.
#' @return Character vector with escaped XML entities.
#' @keywords internal
escape_xml_string <- function(string) {
  string <- gsub("&", "&amp;", string, fixed = TRUE)
  string <- gsub("<", "&lt;", string, fixed = TRUE)
  string <- gsub(">", "&gt;", string, fixed = TRUE)
  string <- gsub('"', "&quot;", string, fixed = TRUE)
  string <- gsub("'", "&apos;", string, fixed = TRUE)
  return(string)
}

# ==============================================================================
# 2. OpenXML Operation Wrapper
# ==============================================================================

#' ZIP Wrapper for Excel OpenXML Manipulation
#'
#' Unzips an Excel file into a temporary directory, executes a core logic function,
#' and optionally recompresses the directory back into an .xlsx file.
#'
#' @param input_xlsx Character scalar. Path to the input .xlsx file.
#' @param output_xlsx Character scalar or NULL. Path to save the processed .xlsx file.
#'   If NULL, automatic recompression is skipped.
#' @param core_func Function. A callback function that takes `temp_dir` as its first argument.
#' @param ... Additional arguments passed onto `core_func`.
#' @return Invisible result of `core_func`.
#' @keywords internal
with_zip_wrapper <- function(input_xlsx, output_xlsx = NULL, core_func, ...) {
  abs_in <- normalizePath(input_xlsx, winslash = "/", mustWork = FALSE)
  validate_xlsx_ext(abs_in)

  temp_dir <- normalizePath(tempfile("parcxl_"), winslash = "/", mustWork = FALSE)
  dir.create(temp_dir, showWarnings = FALSE, recursive = TRUE)
  on.exit(unlink(temp_dir, recursive = TRUE), add = TRUE)

  zip::unzip(abs_in, exdir = temp_dir)

  res <- core_func(temp_dir, ...)

  if (!is.null(output_xlsx)) {
    abs_out <- normalizePath(output_xlsx, winslash = "/", mustWork = FALSE)
    validate_xlsx_ext(abs_out)

    all_files <- list.files(temp_dir, recursive = TRUE, all.files = TRUE, no.. = TRUE)

    tmp_out <- normalizePath(tempfile(fileext = ".xlsx"), winslash = "/", mustWork = FALSE)
    on.exit(unlink(tmp_out), add = TRUE)

    zip::zip(
      zipfile = tmp_out,
      files = all_files,
      root = temp_dir
    )

    file.copy(tmp_out, abs_out, overwrite = TRUE)
  }

  return(invisible(res))
}

# ==============================================================================
# 3. Formula Removal Functionality
# ==============================================================================

#' Core Logic to Strip Formulas with Data Integrity
#'
#' Parses worksheet XML files, removes the `<f>` formula nodes while keeping
#' the evaluated `<v>` nodes intact, and cleans up calculation chain references.
#'
#' @param temp_dir Character scalar. Path to the extracted OpenXML temporary directory.
#' @return NULL
#' @keywords internal
core_remove_formula <- function(temp_dir) {
  sheets_dir <- file.path(temp_dir, "xl", "worksheets")
  sheet_files <- list.files(sheets_dir, pattern = "\\.xml$", full.names = TRUE)

  for (sheet_path in sheet_files) {
    doc <- xml2::read_xml(sheet_path)
    nodes <- xml2::xml_find_all(doc, ".//*[local-name()='f']")

    if (length(nodes) > 0) {
      parents <- xml2::xml_parent(nodes)
      for (p in parents) {
        if (identical(xml2::xml_attr(p, "t"), "str")) {
          xml2::xml_attr(p, "t") <- NULL
        }
      }
      xml2::xml_remove(nodes)
    }
    xml2::write_xml(doc, sheet_path)
  }

  calc_chain_path <- file.path(temp_dir, "xl", "calcChain.xml")
  if (file.exists(calc_chain_path)) {
    file.remove(calc_chain_path)

    ct_path <- file.path(temp_dir, "[Content_Types].xml")
    if (file.exists(ct_path)) {
      ct_doc <- xml2::read_xml(ct_path)
      xml2::xml_remove(xml2::xml_find_all(ct_doc, ".//*[local-name()='Override' and @PartName='/xl/calcChain.xml']"))
      xml2::write_xml(ct_doc, ct_path)
    }

    rels_path <- file.path(temp_dir, "xl", "_rels", "workbook.xml.rels")
    if (file.exists(rels_path)) {
      rels_doc  <- xml2::read_xml(rels_path)
      target_nodes <- xml2::xml_find_all(
        rels_doc,
        ".//*[local-name()='Relationship' and (contains(@Target, 'calcChain') or contains(@Target, 'calcchain'))]"
      )
      xml2::xml_remove(target_nodes)
      xml2::write_xml(rels_doc, rels_path)
    }
  }
}

#' Remove Formulas from an Excel File
#'
#' Extracts an .xlsx archive, drops all formula nodes while keeping the current
#' calculated values intact, and saves the output as a streamlined, value-only workbook.
#'
#' @param input_xlsx Character scalar. Path to the source .xlsx file.
#' @param output_xlsx Character scalar. Path where the flattened .xlsx file should be written.
#' @return Invisible NULL.
#' @export
remove_formula <- function(input_xlsx, output_xlsx) {
  abs_in  <- normalizePath(input_xlsx, winslash = "/", mustWork = FALSE)
  abs_out <- normalizePath(output_xlsx, winslash = "/", mustWork = FALSE)

  if (abs_in == abs_out) {
    stop("Error: 'input_xlsx' and 'output_xlsx' cannot be the same file to prevent data loss.", call. = FALSE)
  }

  with_zip_wrapper(
    input_xlsx  = abs_in,
    output_xlsx = abs_out,
    core_func   = core_remove_formula
  )
}

# ==============================================================================
# 4. Sheet Extraction & Exporting Functionality
# ==============================================================================

#' Generate a Pristine, Single-Sheet OpenXML Structural Template
#'
#' Constructs minimal, standards-compliant workbook components
#' optimized for cross-platform UTF-8 encoding.
#'
#' @param target_dir Character scalar. Directory path to generate the skeleton.
#' @param sheet_name Character scalar. Visible name assigned to the single worksheet.
#' @param has_shared_strings Logical. If TRUE, creates mapping declarations for text lookup.
#' @param has_theme Logical. If TRUE, creates configuration paths for layout styling.
#' @return NULL
#' @keywords internal
write_minimal_template <- function(target_dir, sheet_name, has_shared_strings, has_theme) {
  dir.create(file.path(target_dir, "_rels"), showWarnings = FALSE, recursive = TRUE)
  dir.create(file.path(target_dir, "xl", "_rels"), showWarnings = FALSE, recursive = TRUE)
  dir.create(file.path(target_dir, "xl", "worksheets"), showWarnings = FALSE, recursive = TRUE)
  if (has_theme) dir.create(file.path(target_dir, "xl", "theme"), showWarnings = FALSE, recursive = TRUE)

  escaped_sheet_name <- escape_xml_string(sheet_name)

  # _rels/.rels
  rels_dot_rels <- '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'
  writeLines(enc2utf8(rels_dot_rels), file.path(target_dir, "_rels", ".rels"), useBytes = TRUE)

  # xl/workbook.xml
  wb_xml <- sprintf('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="%s" sheetId="1" r:id="rId1"/></sheets><calcPr calcId="0"/></workbook>', escaped_sheet_name)
  writeLines(enc2utf8(wb_xml), file.path(target_dir, "xl", "workbook.xml"), useBytes = TRUE)

  # xl/_rels/workbook.xml.rels
  rels_head <- '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
  if (has_theme) rels_head <- paste0(rels_head, '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>')
  if (has_shared_strings) rels_head <- paste0(rels_head, '<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>')
  rels_xml <- paste0(rels_head, '</Relationships>')
  writeLines(enc2utf8(rels_xml), file.path(target_dir, "xl", "_rels", "workbook.xml.rels"), useBytes = TRUE)

  # xl/worksheets/sheet1.xml
  sheet1_xml <- '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetData/></worksheet>'
  writeLines(enc2utf8(sheet1_xml), file.path(target_dir, "xl", "worksheets", "sheet1.xml"), useBytes = TRUE)

  # [Content_Types].xml
  ct_xml <- '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
  if (has_theme) ct_xml <- paste0(ct_xml, '<Override PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>')
  if (has_shared_strings) ct_xml <- paste0(ct_xml, '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>')
  ct_xml <- paste0(ct_xml, '</Types>')
  writeLines(enc2utf8(ct_xml), file.path(target_dir, "[Content_Types].xml"), useBytes = TRUE)
}

#' Core Logic to Filter and Extract Sheet Components Into Isolated Workbooks
#'
#' Maps cell-level content nodes (`sheetData`) directly into pristine standalone
#' single-sheet templates, avoiding structural metadata conflicts.
#'
#' @param temp_dir Character scalar. Path to the extracted OpenXML temporary directory.
#' @param output_dir Character scalar. Path to the destination directory for outputting individual files.
#' @return NULL
#' @keywords internal
core_export_sheets <- function(temp_dir, output_dir) {
  core_remove_formula(temp_dir)

  has_shared_strings <- file.exists(file.path(temp_dir, "xl", "sharedStrings.xml"))
  has_theme          <- file.exists(file.path(temp_dir, "xl", "theme", "theme1.xml"))

  wb_path <- file.path(temp_dir, "xl", "workbook.xml")
  wb_doc  <- xml2::read_xml(wb_path)
  sheet_nodes <- xml2::xml_find_all(wb_doc, ".//*[local-name()='sheet']")

  rels_path <- file.path(temp_dir, "xl", "_rels", "workbook.xml.rels")
  rels_doc  <- xml2::read_xml(rels_path)

  sheet_meta <- lapply(sheet_nodes, function(node) {
    list(
      name = xml2::xml_attr(node, "name"),
      rId  = xml2::xml_attr(node, "id")
    )
  })

  for (i in seq_along(sheet_meta)) {
    rId <- sheet_meta[[i]]$rId
    rel_node <- xml2::xml_find_all(rels_doc, sprintf(".//*[local-name()='Relationship' and (@Id='%s' or @id='%s')]", rId, rId))
    if (length(rel_node) == 0) {
      sheet_meta[[i]]$file_name <- NA
      next
    }
    sheet_meta[[i]]$file_name <- basename(xml2::xml_attr(rel_node, "Target"))
  }

  for (i in seq_along(sheet_meta)) {
    target <- sheet_meta[[i]]
    if (is.na(target$file_name)) next

    num_str <- sprintf("%03d", i)
    output_filename <- paste0(num_str, "_", target$name, ".xlsx")
    output_path <- normalizePath(file.path(output_dir, output_filename), winslash = "/", mustWork = FALSE)

    sub_temp_dir <- normalizePath(tempfile("sub_minimal_"), winslash = "/", mustWork = FALSE)
    dir.create(sub_temp_dir, showWarnings = FALSE)

    write_minimal_template(sub_temp_dir, target$name, has_shared_strings, has_theme)

    src_sheet_path <- file.path(temp_dir, "xl", "worksheets", target$file_name)
    dest_sheet_path <- file.path(sub_temp_dir, "xl", "worksheets", "sheet1.xml")

    src_doc <- xml2::read_xml(src_sheet_path)
    src_data <- xml2::xml_find_first(src_doc, ".//*[local-name()='sheetData']")

    dest_doc <- xml2::read_xml(dest_sheet_path)
    dest_data <- xml2::xml_find_first(dest_doc, ".//*[local-name()='sheetData']")

    xml2::xml_replace(dest_data, src_data)
    xml2::write_xml(dest_doc, dest_sheet_path)

    file.copy(file.path(temp_dir, "xl", "styles.xml"), file.path(sub_temp_dir, "xl", "styles.xml"), overwrite = TRUE)

    if (has_shared_strings) {
      file.copy(file.path(temp_dir, "xl", "sharedStrings.xml"), file.path(sub_temp_dir, "xl", "sharedStrings.xml"), overwrite = TRUE)
    }

    if (has_theme) {
      file.copy(
        file.path(temp_dir, "xl", "theme", "theme1.xml"),
        file.path(sub_temp_dir, "xl", "theme", "theme1.xml"),
        overwrite = TRUE
      )
    }

    all_sub_files <- list.files(sub_temp_dir, recursive = TRUE, all.files = TRUE, no.. = TRUE)
    zip::zip(zipfile = output_path, files = all_sub_files, root = sub_temp_dir)

    unlink(sub_temp_dir, recursive = TRUE)
  }
}

#' Export an Excel File into Separate Value-Only Sheets
#'
#' Deconstructs a multi-sheet .xlsx file, flattens all internal cell formulas into values,
#' and pipes each sheet layout out into clean, standalone, single-sheet Excel files.
#'
#' @param input_xlsx Character scalar. Path to the source multi-sheet .xlsx file.
#' @param output_dir Character scalar. Path to the destination directory where separated files will be written.
#' @return Invisible NULL.
#' @export
export_sheets <- function(input_xlsx, output_dir) {
  abs_in <- normalizePath(input_xlsx, winslash = "/", mustWork = FALSE)
  validate_xlsx_ext(abs_in)

  abs_out_dir <- normalizePath(output_dir, winslash = "/", mustWork = FALSE)
  dir.create(abs_out_dir, showWarnings = FALSE, recursive = TRUE)

  with_zip_wrapper(
    input_xlsx  = abs_in,
    output_xlsx = NULL,
    core_func   = core_export_sheets,
    output_dir  = abs_out_dir
  )
}
