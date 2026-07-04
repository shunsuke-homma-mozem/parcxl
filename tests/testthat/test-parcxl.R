test_that("remove_formula drops formula nodes but preserves current values", {
  raw_xlsx <- system.file("extdata", "test.xlsx", package = "parcxl")
  out_xlsx <- tempfile(fileext = ".xlsx")

  remove_formula(raw_xlsx, out_xlsx)

  expect_true(file.exists(out_xlsx))

  # Inspect internal XML to verify formula removal
  test_dir <- tempfile(pattern = "inspect_")
  zip::unzip(out_xlsx, exdir = test_dir)

  sheet1_path <- file.path(test_dir, "xl", "worksheets", "sheet1.xml")
  doc <- xml2::read_xml(sheet1_path)

  # Ensure all formula tags <f> are stripped, but value tags <v> remain
  expect_equal(length(xml2::xml_find_all(doc, ".//*[local-name()='f']")), 0)
  expect_gt(length(xml2::xml_find_all(doc, ".//*[local-name()='v']")), 0)

  unlink(out_xlsx)
  unlink(test_dir, recursive = TRUE)
})

test_that("export_sheets divides sheets and formats names correctly", {
  raw_xlsx <- system.file("extdata", "test.xlsx", package = "parcxl")
  out_dir  <- tempfile(pattern = "test_export_")

  export_sheets(raw_xlsx, out_dir)

  # Check if expected file naming patterns exist
  expect_true(file.exists(file.path(out_dir, "001_Sheet1.xlsx")))
  expect_true(file.exists(file.path(out_dir, "002_Sheet2.xlsx")))

  # Verify that the extracted sheet has dropped formula nodes but kept values
  test_dir <- tempfile(pattern = "inspect_export_")
  zip::unzip(file.path(out_dir, "001_Sheet1.xlsx"), exdir = test_dir)

  sheet1_path <- file.path(test_dir, "xl", "worksheets", "sheet1.xml")
  doc <- xml2::read_xml(sheet1_path)

  expect_equal(length(xml2::xml_find_all(doc, ".//*[local-name()='f']")), 0)
  expect_gt(length(xml2::xml_find_all(doc, ".//*[local-name()='v']")), 0)

  unlink(out_dir, recursive = TRUE)
  unlink(test_dir, recursive = TRUE)
})
