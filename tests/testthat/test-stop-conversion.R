test_that("a failed conversion says what the application reported", {
  res <- list(
    status = 1L,
    stderr = "/tmp/Rtmp/file1.applescript:1243:1249: execution error: The variable theActiveDoc is not defined. (-2700)\n"
  )
  expect_error(
    doconv:::stop_conversion("a.docx", res),
    "could not convert a.docx: The variable theActiveDoc is not defined. (-2700)",
    fixed = TRUE
  )
})

test_that("a run that wrote nothing says so", {
  expect_error(
    doconv:::stop_conversion("a.xlsx", list(status = 0L, stderr = "")),
    "could not convert a.xlsx: no file was written",
    fixed = TRUE
  )
})

test_that("an update failure names the update", {
  expect_error(
    doconv:::stop_conversion("a.docx", list(status = 1L, stderr = "denied"), verb = "update"),
    "could not update a.docx: denied",
    fixed = TRUE
  )
})
