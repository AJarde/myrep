#' Sheet loader (simplified)
#'
#' Loads data from an excel file and sheet into a dataframe.
#'
#' Loads a specified sheet, using the first (or other, if multiple heading rows
#' present) row as column names.
#'
#' @param file_name A string with the the excel file name in the current working directory.
#' @param sheet_name A string with the name of the sheet with the desired data.
#' @param nrows_heading Number of heading rows (not considered data). By default
#' assumed 1
#' @param names_row What row contain the column names? Assumed first one by default.
#' @param rowlimit Sets a limit to the number of rows to be imported.
#'
#' @return A data frame
#'
#' @examples
#' \dontrun{
#' file <- "my_Excel_file.xlsx"
#' sheet <- "study_data"
#' sheet_loader_simple(file_name = file,
#'                     sheet_name = sheet,
#'                     nrows_heading = 2,
#'                     names_row = 2,
#'                     row_limit = 100)
#' }
#'
#' @export
sheet_loader <- function(file_name, sheet_name, nrows_heading = 1, names_row =1, rowlimit = 1000) {
  file <- file_name
  sheet <- sheet_name
  head_rows <- nrows_heading # How many heading rows are there? By default assumed 1
  if(names_row == 0) { names_row <- head_rows } # what row contain the column names? Assumed first one by default
  data <- as.data.frame(readxl::read_excel(file, sheet = sheet, col_names = FALSE, n_max = rowlimit, .name_repair = "unique_quiet"))
  if (nrow(data)>=(rowlimit-1)) {
    #cat("Only ", rowlimit, " rows imported. Increase n_max to make sure you capture all your data")
    errormessage <- paste0("Only ", rowlimit, " rows imported. Increase n_max to make sure you capture all your data")
    stop(errormessage)
  }
  names(data) <- data[names_row,]
  SheetDat <- data[-(1:head_rows),]
  #SheetDat <- SheetDat[which(SheetDat[,1] == consensus),]   # keep consensus row only
  SheetDat <- SheetDat[rowSums(is.na(SheetDat)) < ncol(SheetDat)-1,] # Removes empty rows or rows with all except 1 (CONS) being NA
  SheetDat[SheetDat == "NA" | SheetDat == "--" | SheetDat == "---" ] <- NA

  return(SheetDat)
}

#' Excel corrector
#'
#' Correct numbers distorted by Excel importation as text
#'
#' Sometimes, when R imports data from excel, some numbers are not
#'                imported as expected and are slightly off. For example 2.999999
#'                or 3.0000001 instead of 3. xcl_correct finds values with "0000"
#'                or "999" and rounds them to 'roundvalue' digits.
#'
#' @param numastext A vector (either string or numeric) with the potentially problematic numbers.
#' @param roundvalue An integer number indicating the number of digits to which the number should be rounded to (default is 1).
#'
#' @return A numerical vector of same length as \code{numastext}
#'
#' @examples
#' values_after_importing_excel_string <- c("2.999999999", "4.0000000001", "7.123456", "2")
#' xcl_correct(values_after_importing_excel_string)
#' # 2.999999999  changed to  3 .
#' # 4.0000000001  changed to  4 .
#' # "3"        "4"        "7.123456" "2"

#'
#' values_after_importing_excel_num <- c(2.999999999, 4.0000000001, 7.123456, 2)
#' xcl_correct(values_after_importing_excel_num)
#' # 2.999999999  changed to  3
#' # 4.0000000001  changed to  4
#' # "3"        "4"        "7.123456" "2"
#' @export
xcl_correct <- function(numastext, roundvalue=1) {
  output <- numastext
  n <- 1
  for (n in 1:length(numastext)) {
    if (grepl("0000", numastext[n], fixed = TRUE) == TRUE | grepl("999", numastext[n], fixed = TRUE) == TRUE) {
      output[n] <- round(as.numeric(numastext[n]), roundvalue)
      cat(numastext[n], " changed to ", output[n], "\n")
    } else {
      output[n] <- numastext[n]
    }
  }
  return(output)
}

#' Grouper
#'
#' Prepares tables with up to three levels of groupings.
#'
#' This function groups rows according to up to three variables, adding
#'            headings and subheadings (if desired). A typical example would be to
#'            group study results by drug type (1st level), then study (2nd level),
#'            then each outcome in a separate row.
#'
#'            For the specific case of outcome tables, it is possible to define
#'            subsets of outcomes of interest (e.g. primary outcomes only) using
#'            \code{outcomeslist}.
#'
#'            \bold{The output of this function is meant to be used in conjunction with the 'Table editor' excel file}, which applies formatting automatically based on this function's output.
#'
#' @param subsetvar Use this to select a subset of the dataframe based on the value of the \code{subsetvar}. This could be used to add another level of filtering (i.e. different tables for each subset)
#' @param subsetnumber Indicate what values of the \code{subsetvar} will be included in the table by defining the list of values in the \code{subsetlist} (can be a list of lists).
#'  Use 0 for all and -1 to not apply any filter at all (will include values not in the list)
#' @param outsvar Indicate the name of the variable with the outcome names (Leave blank if no filtering or sorting based on outcome names is desired). Use this to select a subset of outcomes to be reported, such as primary outcomes only, secondary outcomes, etc.
#'  The order of outcomes in the table is defined by the order in the \code{outcomeslist}. It does not have to be an exhaustive list (outcomes not listed will be added after the listed ones in alhpabetical order).
#' @param outcomeslist Specify a list of string vectors containing groups of variables, such as primary outcomes for the first vector, secondary outcomes for the second vector, safety outcomes for the third, PRO for the fourth, etc. (see Example).
#'  The order of the outcomes in each vector will be the one used in the table. The list does not have to be exhaustive.
#' @param outsnumber Indicate what outcomes of the \code{outsvar} will be included in the table by defining the list of values in the outcomeslist below (can be a list of lists).
#'  Use 0 for all and -1 to not apply any filter at all (will include values not in the list)
#' @param firstcol Indicate what will be the first column of the table. By default, this is \code{outsvar}. Headings and subheadings will be added on top of this column.
#' @param intsvar indicate what variable contains info on interventions. This will be the last level of sorting.
#'  Specify reference interventions (e.g. "Placebo") in the \code{referencelist}. These interventions will be sorted last every time.
#' @param referencelist Provide a vector of values to be considered as reference groups (e.g. "Placebo"). These will be sorted last when generating tables.
#' @param l1var First level variable. This will be the dark(er) blue heading with bold font in the table.
#' @param l2var Second level variable. This will be the light blue heading with '>' and italics font in the table.
#' @param l3var Third level variable. This will be indented i the light blue heading with "     > " and italics font in the table.
#' @param sort1 First level of sorting. By default this is the outcome variable (\code{outsvar}).
#' @param sort2 Second level of sorting. By default this is the intervention variable (\code{intsvar}).
#'  It is recommended to leave this blank, rather than writing the intervention variable here again, as by default \code{intsvar} is sorted, but leaving reference arms at the bottom. Specifying the intervention variable in \code{sort2} would override this, presenting interventions in alphabetical order, regardless of them being a reference group or not.
#'
#' @return A data frame
#'
#' @examples
#' \dontrun{
#' outcomeslist <- list(c("IGA 0/1", "EASI75"),            # primary outcomes
#'                      c("EASI90",                        # secondary efficacy outcomes
#'                        "SCORAD"),
#'                      c("AE",                            # secondary safety outcomes
#'                        "Discontinuation due to AE"),
#'                      c("CDLQI",                         # secondary PRO outcomes
#'                        "POEM"))
#' # Study Characteristics table example
#' table <- grouper(dframe = df,
#'                  subsetvar = "",           # No subset variable to filter the dataframe by. Could be omitted (it's the default)
#'                  subsetnumber = -1,        # Do not filter by subset variable. Could be omitted (it's the default)
#'                  outsvar = "",             # No outcome variables reported. Could be omitted (it's the default)
#'                  outsnumber = -1,          # Do not filter by outcomes. Could be omitted (it's the default)
#'                  firstcol = "STUDYLABEL",  # First column
#'                  intsvar = "",             # No intervention variable. Could be omitted (it's the default)
#'                  referencelist = "",        # No intervention, so no reference intervention needed. (Ignored if no intsvar)
#'                  l1var = "STUDY_DRUG",     # Groups table by study drug
#'                  l2var = "",               # No level 2 grouping. Could be omitted (it's the default)
#'                  l3var = "",               # No level 3 grouping. Could be omitted (it's the default)
#'                  sort1 = "YEAR",           # Sort studies (inside each group) by year
#'                  sort2 = "STUDYLABEL")     # Sort studies (2nd level) by study label (Author-year)
#' }
#' @export
grouper <- function(dframe, subsetvar = "", subsetnumber= -1, outsvar = "", outcomeslist = "", outsnumber=-1, firstcol = "", intsvar = "", referencelist = c("Placebo"),
                    l1var = "", l2var = "", l3var = "", sort1 = "", sort2 = "") {
  # subsetvar : Use this to select a subset of the dataframe based on the value of the subsetvar. This could be used to add another level of filtering (i.e. different tables for each subset)
  # subsetnumber : Indicate what values of the subsetvar will be included in the table by defining the list of values in the subsetlist below (can be a list of lists).
  #                Use 0 for all and -1 to not apply any filter at all (will include values not in the list)
  # outsvar : Use this to select a subset of outcomes to be reported, such as primary outcomes only, secondary outcomes, etc.
  #           The order of outcomes in the table is defined by the order in the outcomeslist below. It does not have to be an exhaustive list (outcomes not listed will be added after the listed ones in alhpabetical order).
  # outsnumber : Indicate what outcomes of the outsvar will be included in the table by defining the list of values in the outcomeslist below (can be a list of lists).
  #              Use 0 for all and -1 to not apply any filter at all (will include values not in the list)
  # firstcol : Indicate what will be the first column of the table. By default, this is outsvar. Headings and subheadings will be added on top of this column
  # intsvar : indicate what variable contains info on interventions. This will be the last level of sorting.
  #           Specify reference interventions (e.g. "Placebo") in the referencelist below. These interventions will be sorted last every time.
  # l1var : First level variable. This will be the dark(er) blue heading with bold font in the table.
  # l2var : Second level variable. This will be the light blue heading with '>' and italics font in the table
  # l3var : Third level variable. This will be indented i the light blue heading with "\n     > " and italics font in the table
  # sort1 : First level of sorting. By default this is the outcome variable (outsvar)
  # sort2 : Second level of sorting. By default this is the intervention variable (intsvar).
  #         It is recommended to leave this blank, rather than writing the intervention variable here again, as by defaults intsvar is sorted, but leaving reference arms at the bottom.
  #         Specifying the intervention variable in sort2 would override this, presenting interventions in alphabetical order, regardless of them being a reference group or not.
  #

  if (subsetvar != "") {
    # subsetlist <- list(c("Abrocitinib", "Baricitinib", "Ivarmacitinib", "Lebrikizumab", "Nemolizumab", "Stapokibart", "Tralokinumab", "Upadacitinib"))
    subsetlist <- list(c("none"),
                       unique(dframe[,subsetvar])[unique(dframe[,subsetvar]) != "none"])
  }

  # Indicate what outcomes of the outsvar will be included in the table. This could be a single number or a vector of numbers.
  # The order of outcomes in the table is defined by the order provided in outsnumber and then the outcomeslist below.
  # The list below does not have to be an exhaustive list (outcomes not listed will be added after the listed ones in alhpabetical order).
  # outcomeslist <- list(c("IGA 0/1", "EASI75"),            # primary outcomes
  #                      c("EASI90",                        # secondary efficacy outcomes
  #                        "SCORAD"),
  #                      c("AE",                            # secondary safety outcomes
  #                        "Discontinuation due to AE"),
  #                      c("CDLQI",                         # secondary PRO outcomes
  #                        "POEM"),
  #                      c("Acne",
  #                        "Herpes zoster"),
  #                      c("URTI (Laryngitis)", "URTI (Nasopharyngitis)", "URTI (Peritonsillar abscess)",
  #                        "URTI (Upper respiratory tract infection)", "URTI (Viral upper respiratory tract infection)"))

  # Specify reference interventions (e.g. "Placebo") in the referencelist below. These interventions will be sorted last every time.
  #referencelist <- c("Placebo", "Placebo + TCS")
  #################################

  # Move first column (outsvar y default) to the front
  if (firstcol == "") {
    if (outsvar == "") { stop("outsvar and firstcol can't both be empty") }
    firstcol <- outsvar
  }
  dframe <- dframe[, c(firstcol, names(dframe)[!names(dframe) %in% firstcol])]

  # Sort interventions moving reference interventions (e.g. placebo) defined in the referencelist to the end
  if(intsvar != "") {
    dframe$intsorter <- dframe[, intsvar]
    p <- 1
    for (p in 1:length(referencelist)) {
      sel <- which(dframe$intsorter == referencelist[p])
      dframe[sel, "intsorter"] <- paste0("ZZZ", dframe[sel, "intsorter"])
    }
  }

  # Sort outcomes in table as they are sorted in outcomeslist
  outsorder <- unlist(outcomeslist)
  if (outsvar != "") {
    outsorder <- c(outsorder, unique(dframe[, outsvar])[!unique(dframe[, outsvar]) %in% outsorder])
    dframe$outsorder <- unlist(apply(dframe, 1, function(x) {
      temp <- which(outsorder == x[outsvar])
      if(length(temp) == 0) { temp <- 99 }
      return(temp) }), use.names=FALSE)
  }
  #
  #  # treatorder <- c("TPN", "PPN", "PN", "PN+EN", "EN", "ON", "IV fluids", "Other", "no nutritional support")
  # dframe$torder <- rep(99, nrow(dframe))
  # if("TREAT" %in% names(dframe)) {
  #   dframe$torder <- unlist(apply(dframe, 1, function(x) { which(treatorder == str_replace_all(x["TREAT"], "[:digit:]", "")) }), use.names=FALSE)
  #   #apply(dframe, 1, function(x) { which(treatorder == x["TREAT"]) })[which(!lengths((apply(dframe, 1, function(x) { which(treatorder == x["TREAT"]) }))))]
  # }

  # Get CIDs of studies with the given intervention as the main intervention.
  # CIDs <- unique(dframe[which(dframe$INT1 == subset), "CID"])

  # Define subset filter
  if (subsetvar != "") {
    if (subsetnumber == 0) {
      subset <- unlist(subsetlist)
    } else {
      subset <- subsetlist[[subsetnumber]]
    }
  }
  # Filter by subsetvar
  if (subsetnumber != -1) {
    dframe <- dframe[which(dframe[, subsetvar] %in% subset), ]
  }

  # Define outcome filter
  chosenouts <- character()
  if (outsnumber[1] != -1) {
    if (outsnumber[1] == 0) {
      chosenouts <- unlist(outcomeslist)
    } else {
      for (l in 1: length(outsnumber)) {
        chosenouts <- c(chosenouts, outcomeslist[[outsnumber[l]]])
      }
    }
  }
  # Filter by outcome
  if (outsnumber[1] != -1) {
    for (o in 1:nrow(dframe)) {
      dframe[o, "selected_out"] <- FALSE
      for(o2 in 1:length(chosenouts)) {
        if(chosenouts[o2] == dframe[o, outsvar]) {
          dframe[o, "selected_out"] <- TRUE
        }
        # Version below for when outcomes are not cleanly written (e.g. "EASI75 w3" and we want to capture all EASI75)
        # if(grepl(chosenouts[o2], dframe[o, outsvar] ,fixed=TRUE)) {
        #         dframe[o, "selected_out"] <- TRUE
        #         dframe[o, "clean_out"] <- chosenouts[o2]
        # }
      }
    }
    dframe <- dframe[which(dframe$selected_out==TRUE),]
  }

  # headings <- unique(dframe[, l1var]) # This will be the dark(er) blue heading with bold font in the table
  # include_headings <- TRUE
  if (l1var != "") {
    include_headings <- TRUE
    level1var <- l1var
  } else {
    dframe$noL1 <- "no level 1"
    include_headings <- FALSE
    level1var <- "noL1"
  }
  headings <- unique(dframe[, level1var]) # This will be the dark(er) blue heading with bold font in the table

  if (l2var != "") {
    include_subheadings <- TRUE
    level2var <- l2var
  } else {
    dframe$noL2 <- "no level 2"
    include_subheadings <- FALSE
    level2var <- "noL2"
  }
  subheadings <- sort(unique(dframe[, level2var])) # This will be te light blue heading with '>' and italics font in the table

  if (l3var != "") {
    dframe$extralevel <- paste0(dframe[, level2var], "\n     > ", dframe[, l3var])
    subheadings <- sort(unique(dframe[, "extralevel"]))
    level2var <- "extralevel"
  }

  mtable <- dframe[0,]
  if (sort1 == "") {
    if (outsvar != "") {
      sort1 <- "outsorder"
    } else {
      sort1 <- "firstcol"
    }
  }
  if (sort2 == "") {
    if (intsvar != "") {
      sort2 <- "intsorter"
    } else {
      sort2 <- sort1
    }
  }
  h <- 1
  for(h in 1:length(headings)) {
    cat("\n Heading: ", headings[h])
    subtable <- dframe[which(dframe[, level1var] %in% headings[h]), ]
    subtable <- subtable[, ! names(subtable) %in% level1var, drop = F]
    newsubtable <- subtable[0,]
    sh <- 1
    for(sh in 1:length(subheadings)) {
      if(sum(subtable[, level2var] %in% subheadings[sh])>0) {
        cat("\n subHeading: ", subheadings[sh])
        subsubtable <- subtable[which(subtable[, level2var] %in% subheadings[sh]), ]
        subsubtable <- subsubtable[, ! names(subsubtable) %in% level2var, drop = F]
        subsubtable <- subsubtable[order(subsubtable[, sort1], subsubtable[, sort2]),]
        if(include_subheadings == TRUE) {
          subsubtable <- rbind(c(paste0(" > ", subheadings[sh]), rep(" ", ncol(subsubtable)-1)), subsubtable)
        }
        newsubtable <- rbind(newsubtable, subsubtable)
      }
    }
    subtable <- newsubtable
    if(include_headings == TRUE) {
      # subtable <- rbind(c(str_to_title(headings[h]), rep(" ", ncol(subtable)-1)), subtable)
      subtable <- rbind(c(headings[h], rep(" ", ncol(subtable)-1)), subtable)
    }
    mtable <- rbind(mtable, subtable)
  }
  mtable <- mtable[, ! names(mtable) %in% c("intsorter", "outsorder", "selected_out"), drop = F]
  if(subsetnumber > 0) {
    cat("\nSUBSET where", subsetvar, " = ", unlist(subset))
  }
  return(mtable)
}


#' Summarizer (cont. outcomes)
#'
#' Combines data from continuous data into mean (SD), median (IQR), etc.
#'
#' Continuous data can be characterized in a variety of ways, including
#' mean and median for central tendency and SD, SE, IQR and range for dispersion.
#' This function decides, based on the available data, what format to use and
#' combines it in a report-friendly way.
#' Mean (with SD over SE) is given preference over Median (with IQR over range),
#' although most of the time this will be decided based on available data.
#'
#' @param db The database with the data
#' @param expand A string with the variable prefix for when variable names use
#'              the pattern below (as in the Clifton Insight DEFs). Leave blank
#'              if this is not the case:
#'              \itemize{
#'               \item \code{expand}_MEAN
#'               \item \code{expand}_SD
#'               \item \code{expand}_SE
#'               \item \code{expand}_MEDIAN
#'               \item \code{expand}_MIN
#'               \item \code{expand}_IQR_LB
#'               \item \code{expand}_IQR_UB
#'               \item \code{expand}_MAX
#'              }
#' @param unit A string with the variable name with information of unit. If there
#'              is no variable matching that name, \code{unit} will be used as a
#'              constant string.
#' @param mean A string with the variable name with information of the mean.
#' @param sd A string with the variable name with information of the SD.
#' @param se A string with the variable name with information of the SE.
#' @param median A string with the variable name with information of the median.
#' @param min A string with the variable name with information of the min. value.
#' @param q1 A string with the variable name with information of the lower bound of the IQR.
#' @param q3 A string with the variable name with information of the upper bound of the IQR.
#' @param max A string with the variable name with information of the max. value.
#' @param missingtext A string with the value to be reported if data is missing.
#'
#' @return A character vector of same length as the number of rows in \code{db}.
#'
#' @examples
#' \dontrun{
#' df$AGE <- cont_summarizer(db = df, expand = "AGE", unit = "years")
#' }

#' @export
cont_summarizer <- function(db, expand="", unit="", mean, sd, se, median, min, q1, q3, max, missingtext="NR") {
  if (expand != "") {
    mean <- paste0(expand, "_MEAN")
    sd <- paste0(expand, "_SD")
    se <- paste0(expand, "_SE")
    median <- paste0(expand, "_MEDIAN")
    min <- paste0(expand, "_MIN")
    q1 <- paste0(expand, "_IQR_LB")
    q3 <- paste0(expand, "_IQR_UB")
    max <- paste0(expand, "_MAX")
  }
  mean_values <- if (is.null(db[[mean]])) rep(NA, nrow(db)) else db[ , mean]
  sd_values <- if (is.null(db[[sd]])) rep(NA, nrow(db)) else db[ , sd]
  se_values <- if (is.null(db[[se]])) rep(NA, nrow(db)) else db[ , se]
  median_values <- if (is.null(db[[median]])) rep(NA, nrow(db)) else db[ , median]
  q1_values <- if (is.null(db[[q1]])) rep(NA, nrow(db)) else db[ , q1]
  q3_values <- if (is.null(db[[q3]][])) rep(NA, nrow(db)) else db[ , q3]
  min_values <- if (is.null(db[[min]])) rep(NA, nrow(db)) else db[ , min]
  max_values <- if (is.null(db[[max]])) rep(NA, nrow(db)) else db[ , max]
  r <- 1
  for (r in 1:nrow(db)) {
    est <- ""
    disp <- ""
    un <- ""
    if(!is.na(mean_values[r])) {
      est <- mean_values[r]
      if(is.na(sd_values[r]) & is.na(se_values[r])) { disp <- "NR" } else {
        if(!is.na(se_values[r])) {  disp <- paste0("SE: ", round(as.numeric(se_values[r]),1))  }
        if(!is.na(sd_values[r])) {  disp <- round(as.numeric(sd_values[r]),1)  }
      }
    }
    if(!is.na(median_values[r])) {
      est <- paste0("median: ", median_values[r])
      if(is.na(q1_values[r]) & is.na(min_values[r])) { disp <- "NR" } else {
        if(!is.na(min_values[r])) {  disp <- paste0("range: ", min_values[r], "-", max_values[r])  }
        if(!is.na(q1_values[r])) {  disp <- paste0("IQR: ", q1_values[r], "-", q3_values[r])  }
      }
    }
    if(is.null(db[r, unit])) {
      un <- paste0(" ", unit)
    } else {
      if(!is.na(db[r, unit])) {
        un <- paste0(" ", str_to_lower(trimws(db[r, unit])))
      }
    }
    db[r,"temp_output"] <- paste0(est, un, " (", disp, ")")
    if(est == "" & disp == "") { db[r, "temp_output"] <- missingtext  }
  }
  #View(db[,c("AGE_MEAN",	"AGE_SD",	"AGE_SE",	"AGE_MEDIAN",	"AGE_IQR_LB",	"AGE_IQR_UB",	"AGE_MIN",	"AGE_MAX", "temp_output")])
  return(db$temp_output)
}

cat_summarizer <- function(db, expand="", N, n, p, return="nandp") {
  if (expand != "") {
    #worknames <- c(paste0(expand, "_N"), paste0(expand, "_P"))
    n <- paste0(expand, "_N")
    p <- paste0(expand, "_P")
  }
  db[,N] <- as.numeric(trimws(db[,N]))
  db[,p] <- as.numeric(trimws(db[,p]))
  db[,n] <- as.numeric(trimws(db[,n]))
  only_n <- which(!is.na(db[,N]) & !is.na(db[,n]) & is.na(db[,p]))
  db[only_n, p] <- round(db[only_n, n] / db[only_n, N] *100, 1)
  only_p <- which(is.na(!is.na(db[,N]) & is.na(db[,N]) & !is.na(db[,p])))
  db[only_p, n] <- round(db[only_p, p]/100 * db[only_p, N])
  db[!is.na(db[,p]), "NANDP"] <- paste0(db[!is.na(db[,p]), n], " (", df[!is.na(db[,p]), p], "%)")
  db[!is.na(db[,p]), "PONLY"] <- paste0(df[!is.na(db[,p]), p], "%")
  if (return == "nandp") { return(db$NANDP) }
  if (return == "ponly") { return(db$PONLY) }
}

XLookup <- function(df_main, link_main, df_source, link_source, get_this_from_source, multiples_handler = "unique_values", sep = ", ") {
  # for each row in 'df_main', it finds the rows in 'df_source' where 'link_source'
  # matches 'link_main' and copies 'get_this_from_source' into 'df_main'. If there
  # are multiple rows in 'df_source' meeting the link condition, 'multiples_handler'
  # specifies how these should be managed: "first_only", "all_concatenated", or
  # "unique_values". Returns a matrix of length nrow(df_main) and width length(get_this_from_source)
  output <- matrix(, nrow = nrow(df_main), ncol = length(get_this_from_source))
  for (r in 1:nrow(df_main)) {
    package <- df_source[which(df_source[,link_source] == df_main[r, link_main]), get_this_from_source]
    # if(class(package) == "data.frame") {
    if (multiples_handler == "unique_values") {
      if(class(package) == "data.frame") {
        package <- apply(package, 2, function(x) {
          paste0(unique(x), collapse = sep)
        })
      } else {
        package <- paste0(unique(package), collapse = sep)
      }
    } else if (multiples_handler == "all_concatenated") {
      if(class(package) == "data.frame") {
        package <- apply(package, 2, function(x) paste0(x, collapse = sep) )
      } else {
        package <- paste0(package, collapse = sep)
      }
    } else if (multiples_handler == "first_only") {
      if(class(package) == "data.frame") {
        package <- package[1, ]
      } else {
        package <- package[1]
      }

    }
    output[r,] <- package
  }
  if (ncol(output)==1) { output <- as.character(output)  }
  return(output)
}

row_collapser <- function(datframe,  unique_rows_definers, separator,
                          columns2sep = NULL, prefix = NULL, check_yes_value = "", check_yes = "x", check_no = " ") {
  # Combines rows in 'dataframe' that have the same values in 'unique_rows_definers'
  # (list of columns that need to be the same). All unique values in the combined
  # columns are concatenated using the 'separator'. In addition, if specific
  # columns are specified in 'columns2sep', it is possible to separate the unique
  # values into separate columns, which are then checked as yes or no with the
  # values indicated for 'check_yes' or 'check_yes_value' and 'check_no'. If
  # a column name is provided in 'check_yes_value', the value of this column will
  # be used instead of the constant 'check_yes'. New variables created based on
  # the values of 'columns2sep' will be named as paste0('prefix', value). By
  # default (if prefix = NULL), the variable name indicated in 'columns2sep' will
  # be used as 'prefix'. Use 'prefix' = "" to have no prefix. Returns a new data
  # frame.

  if (length(unique_rows_definers)>1) {
    datframe[, "concatfields"] <- apply( datframe[ , unique_rows_definers ] , 1 , paste0 , collapse = ">" )
  } else { datframe[, "concatfields"] <- datframe[ , unique_rows_definers] }

  uniquerows <- unique(datframe[, "concatfields"])
  initial_n_cols <- ncol(datframe)

  # Separates values into columns (checked and not checked)
  if (length(columns2sep)>0) {
    for (v in 1:length(columns2sep)) {
      values_in_col <- sort(unique(datframe[, columns2sep[v]]))
      if (is.null(prefix)) {
        prefix <- paste0(columns2sep[v], "_")
      }
      values2names <- make.names(paste0(prefix, values_in_col))
      for (vc in 1:length(values_in_col)) {
        checked <- datframe[, columns2sep[v]] == values_in_col[vc]
        if (check_yes_value != "") {
          datframe[checked, values2names[vc]] <- datframe[checked, check_yes_value]
          datframe[!checked, values2names[vc]] <- check_no
        } else {
          datframe[checked, values2names[vc]] <- check_yes
          datframe[!checked, values2names[vc]] <- check_no
        }
      }
      cat(columns2sep[v], " split into ", paste0(values2names, collapse = ", "), ". \n")
    }
  }

  # Combines rows
  new_datframe <- datframe[0,]
  for (r in 1: length(uniquerows)) {
    subset <- which(datframe[, "concatfields"] == uniquerows[r])
    subdf <- datframe[subset,]
    # Collapses rows in subset, combining unique values
    for (c in 1:ncol(subdf)) {
      if (c <= initial_n_cols) {
        new_datframe[r, c] <- paste0(unique(subdf[, c]), collapse = separator)
      }
      else {
        if (any(subdf[, c] != check_no)) {
          new_datframe[r, c] <- paste0(unique(subdf[, c][!subdf[, c] %in% check_no]), collapse = "?&*")
        } else {
          new_datframe[r, c] <- check_no
        }
      }
    }
  }
  return(new_datframe)
}

transposer <- function(dframe, axisline = "", multiheads_choice = "", rm_head_row = TRUE, new_header = "") {
  # This function flips 'dframe' around 'axisline', which means that all the columns
  # after the column 'axisline' will be rows in the new dataframe. The former
  # column names will be added as the first column, with the column name 'new_header',
  # and the former first column will be used as column headers.
  # By default, 'axisline' will be assumed to be the first column, but multiple
  # columns can be specified by providing the column name for 'axisline'. Which
  # of those columns will be used as the new column names can be specified in
  # 'multiheads_choice' (that row will be removed from the new dataframe if
  # 'rm_head_row' = TRUE, but not the others). Alternatively, all those columns
  # can be collapsed into a single row using 'multiheads_choice' (if not a column
  # name) as the separator, which would then be used as column names.

  tdframe <- as.data.frame(t(dframe))
  tdframe <- cbind(rownames(tdframe), tdframe)
  # find axisline
  if(axisline == "") { axisline <- colnames(dframe)[1]  }
  if(multiheads_choice == "") { multiheads_choice <- "; "  }
  if(new_header == "") { new_header <- "transposed"  }

  wherestheline <- which(tdframe[, 1] == axisline)
  if (wherestheline>1) {
    header_row <- which(tdframe[1:wherestheline, 1] %in% multiheads_choice)
    if (length(header_row) > 0) {
      # use multiheads_choice as column names (and remove it if specified so)
      colnames(tdframe) <- c(new_header, as.character(tdframe[header_row, (2:ncol(tdframe))]))
      if(rm_head_row == TRUE) {
        tdframe <- tdframe[-header_row, ]
      } else {
        tdframe <- rbind(tdframe[header_row, ], tdframe[-header_row, ])
      }
    } else {
      # combine rows using multiheads_choice as separator and use that as column names (and remove all rows up to the axisline)
      colnames(tdframe)[1] <- new_header
      colnames(tdframe)[2:ncol(tdframe)] <- apply(tdframe[1:wherestheline, 2:ncol(tdframe)], 2, paste0, collapse = multiheads_choice)
      tdframe <- tdframe[-(1:wherestheline), ]
    }
  } else { # Simple case of first column turns to first row
    colnames(tdframe)[1] <- new_header
    colnames(tdframe)[2:ncol(tdframe)] <- tdframe[1, 2:ncol(tdframe)]
    tdframe <- tdframe[-1, ]
  }
  rownames(tdframe) <- 1:nrow(tdframe)
  return(tdframe)
}


block_sort <- function(dframe, var_to_sort_by, var_values_in_order, other_values = "keep") {
  # This function takes a dframe and sorts it based on the values in var_to_sort_by
  # following the order indicated in var_values_in_order. Any rows with a value
  # in var_to_sert_by that is not listed in var_values_in_order are removed unless
  # other_values = "keep", in which case they are appended at the end of the new
  # data frame.
  new_df <- dframe[0,]
  v <- 1
  for (v in 1:length(var_values_in_order)) {
    selection <- which(dframe[, var_to_sort_by] == var_values_in_order[v])
    new_df <- rbind(new_df, dframe[selection, ])
  }
  if (other_values == "keep") {
    selection <- which(!dframe[, var_to_sort_by] %in% var_values_in_order)
    new_df <- rbind(new_df, dframe[selection, ])
  }
  return(new_df)
}
