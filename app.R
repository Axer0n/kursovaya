library(shiny)
library(bslib)
library(DT)
library(openxlsx)
library(readxl)
library(lubridate)

# ---------- Константы и хранилище ----------
DATA_DIR <- "data"
dir.create(DATA_DIR, showWarnings = FALSE)
if (!dir.exists(DATA_DIR) || file.access(DATA_DIR, 2) != 0) {
  DATA_DIR <- file.path(tempdir(), "data")
  dir.create(DATA_DIR, showWarnings = FALSE)
}
EMP_FILE   <- file.path(DATA_DIR, "employees.rds")
MONTHS     <- c("Январь", "Февраль", "Март", "Апрель", "Май", "Июнь", "Июль",
                "Август", "Сентябрь", "Октябрь", "Ноябрь", "Декабрь")
MONTHS_GEN <- c("января", "февраля", "марта", "апреля", "мая", "июня", "июля",
                "августа", "сентября", "октября", "ноября", "декабря")
WD       <- c("Пн", "Вт", "Ср", "Чт", "Пт", "Сб", "Вс")
HOLIDAYS <- "01.01, 02.01, 03.01, 04.01, 05.01, 06.01, 07.01, 08.01, 23.02, 08.03, 01.05, 09.05, 12.06, 04.11"
EMP_COLS <- c("fio", "tabnum", "position", "hire", paste0("d", 1:7), "vac", "fire")

ts_file <- function(y, m) file.path(DATA_DIR, sprintf("tabel_%d_%02d.rds", y, m))
ndays   <- function(y, m) as.integer(days_in_month(as.Date(sprintf("%d-%02d-01", y, m))))

# ---------- Время в формате Ч,ММ ----------
# 7,15 = 7 часов 15 минут; разделитель - запятая или точка
split_hm <- function(x) {
  x <- gsub(",", ".", trimws(as.character(x)), fixed = TRUE)
  v <- suppressWarnings(as.numeric(x))
  h <- floor(v + 1e-9)
  m <- round((v - h) * 100)
  bad <- is.na(v) | v < 0 | m >= 60
  h[bad] <- NA; m[bad] <- NA
  list(h = as.integer(h), m = as.integer(m))
}
parse_hm <- function(x) { s <- split_hm(x); s$h * 60L + s$m }          # в минуты
fmt_min <- function(mins) {
  ifelse(is.na(mins), "",
         ifelse(mins %% 60 == 0, as.character(mins %/% 60),
                sprintf("%d,%02d", mins %/% 60, mins %% 60)))
}
# Сумма: часы и минуты складываются отдельно, каждые 60 минут -> 1 час
sum_hm <- function(x) {
  s <- split_hm(x)
  if (all(is.na(s$h))) return("")
  h <- sum(s$h, na.rm = TRUE); m <- sum(s$m, na.rm = TRUE)
  h <- as.integer(h + m %/% 60); m <- as.integer(m %% 60)
  if (m == 0) as.character(h) else sprintf("%d,%02d", h, m)
}
hm_num <- function(x) {                                                  # для записи в Excel
  v <- parse_hm(x)
  ifelse(is.na(v), NA_real_, v %/% 60 + (v %% 60) / 100)
}

# ---------- Коды ----------
norm_code <- function(x) {
  x <- toupper(trimws(as.character(x)))
  x[is.na(x)] <- ""
  chartr("ABO", "АВО", x)                     # латинские буквы -> кириллица
}
code_stat <- function(codes) {
  codes <- norm_code(codes)
  codes <- codes[codes != "" & codes != "В"]
  if (!length(codes)) return("")
  nm <- sort(unique(codes), method = "radix")
  paste0(nm, "-", vapply(nm, function(z) sum(codes == z), 1L), collapse = ", ")
}
norm_stat <- function(s) {
  s <- gsub("[–—]", "-", s)
  p <- norm_code(gsub("\\s", "", strsplit(s, "[,;]")[[1]]))
  paste(sort(p[p != ""], method = "radix"), collapse = ",")
}

# ---------- Расписание, даты, отпуска ----------
norm_sched <- function(x) {                   # "8,00" / "7.15" / "В"; NA = ошибка
  x <- trimws(x)
  if (x == "" || toupper(x) %in% c("В", "B")) return("В")
  if (!grepl("^\\d{1,2}([.,]\\d{1,2})?$", x)) return(NA_character_)
  mins <- parse_hm(x)
  if (is.na(mins) || mins == 0 || mins > 24 * 60) return(NA_character_)
  sprintf("%d,%02d", mins %/% 60, mins %% 60)
}
valid_date <- function(x) grepl("^\\d{2}\\.\\d{2}\\.\\d{4}$", x) && !is.na(as.Date(x, format = "%d.%m.%Y"))
to_date    <- function(x) as.Date(x, format = "%d.%m.%Y")
mk_date <- function(y, m, d) {
  x <- as.Date(sprintf("%d-%02d-%02d", y, m, d), format = "%Y-%m-%d")
  if (is.na(x)) x <- as.Date(sprintf("%d-%02d-28", y, m), format = "%Y-%m-%d")   # 29.02 в невисокосном году
  x
}
parse_vac <- function(s) {                    # dd.mm-dd.mm[, dd.mm-dd.mm]
  s <- trimws(s)
  if (is.na(s) || s == "") return(list(ok = TRUE, per = NULL))
  parts <- trimws(strsplit(s, ",", fixed = TRUE)[[1]])
  re <- "^(\\d{2})\\.(\\d{2})\\s*-\\s*(\\d{2})\\.(\\d{2})$"
  bad <- list(ok = FALSE, msg = "Отпуска: формат дд.мм-дд.мм[, дд.мм-дд.мм], например 01.07-14.07, 05.10-18.10")
  if (!all(grepl(re, parts))) return(bad)
  per <- do.call(rbind, lapply(parts, function(p) as.integer(regmatches(p, regexec(re, p))[[1]][-1])))
  chk <- function(d, m) !is.na(as.Date(sprintf("2024-%02d-%02d", m, d), format = "%Y-%m-%d"))
  for (k in seq_len(nrow(per)))
    if (!chk(per[k, 1], per[k, 2]) || !chk(per[k, 3], per[k, 4])) return(bad)
  list(ok = TRUE, per = per)
}
vac_dates <- function(s, y) {
  out <- as.Date(character(0))
  p <- parse_vac(s)
  if (!p$ok || is.null(p$per)) return(out)
  for (k in seq_len(nrow(p$per))) {
    a <- mk_date(y, p$per[k, 2], p$per[k, 1]); b <- mk_date(y, p$per[k, 4], p$per[k, 3])
    out <- if (a <= b) c(out, seq(a, b, by = "day"))
    else c(out, seq(mk_date(y, 1, 1), b, by = "day"), seq(a, mk_date(y, 12, 31), by = "day"))
  }
  out
}
parse_hol <- function(s) trimws(strsplit(s, ",", fixed = TRUE)[[1]])

# ---------- Сотрудники ----------
default_emp <- function() data.frame(
  id = as.character(1:4),
  fio = c("Иванов Иван Иванович", "Петрова Анна Сергеевна", "Сидоров Пётр Алексеевич", "Кузнецова Мария Олеговна"),
  tabnum = c("3902", "4271", "3112", "0505"),
  position = c("зав. лаб.", "в.н.с.", "м.н.с.", "инженер"),
  hire = "01.09.2020", fire = "",
  d1 = c("8,00", "7,15", "В", "4,00"), d2 = c("8,00", "7,15", "8,00", "4,00"),
  d3 = c("8,00", "7,15", "8,00", "4,00"), d4 = c("8,00", "7,15", "В", "4,00"),
  d5 = c("7,00", "7,00", "8,00", "4,00"), d6 = "В", d7 = "В",
  vac = c("01.07-14.07", "10.05-23.05, 05.10-18.10", "", "03.08-30.08"),
  stringsAsFactors = FALSE)
load_emp <- function() if (file.exists(EMP_FILE)) readRDS(EMP_FILE) else default_emp()
save_emp <- function(e) saveRDS(e, EMP_FILE)

# ---------- Табель ----------
# ts: year, month, info(fio, tabnum, position), hours/codes (матрицы n x 31), итоги t15h, t15c, tmh, tmc
gen_ts <- function(emp, y, m, six = FALSE, hol = parse_hol(HOLIDAYS), half = FALSE) {
  nd <- ndays(y, m)
  dates <- as.Date(sprintf("%d-%02d-%02d", y, m, 1:nd))
  hire <- to_date(emp$hire); fire <- to_date(emp$fire)
  keep <- (is.na(hire) | hire <= dates[nd]) & (is.na(fire) | fire >= dates[1])
  emp <- emp[keep, , drop = FALSE]; hire <- hire[keep]; fire <- fire[keep]
  n <- nrow(emp)
  hours <- codes <- matrix("", n, 31)
  wd <- wday(dates, week_start = 1)
  day_off <- format(dates, "%d.%m") %in% hol | wd == 7 | (!six & wd == 6)
  lim <- if (half) 15 else nd
  for (i in seq_len(n)) {
    vac <- vac_dates(emp$vac[i], y)
    sch <- unlist(emp[i, paste0("d", 1:7)])
    for (k in 1:lim) {
      d <- dates[k]
      # приоритет: не работает -> отпуск -> праздник/выходной -> личное расписание
      if ((!is.na(hire[i]) && d < hire[i]) || (!is.na(fire[i]) && d > fire[i])) next
      if (d %in% vac) codes[i, k] <- "О"
      else if (day_off[k] || sch[wd[k]] == "В") codes[i, k] <- "В"
      else { codes[i, k] <- "Ф"; hours[i, k] <- fmt_min(parse_hm(sch[wd[k]])) }
    }
  }
  e <- rep("", n)
  list(year = y, month = m,
       info = data.frame(fio = emp$fio, tabnum = emp$tabnum, position = emp$position, stringsAsFactors = FALSE),
       hours = hours, codes = codes, t15h = e, t15c = e, tmh = e, tmc = e)
}
is_half <- function(ts) all(ts$hours[, 16:31] == "") && all(ts$codes[, 16:31] == "")
compute_totals <- function(ts, force_month = FALSE) {
  n <- nrow(ts$info)
  f <- function(M, cols, fun) vapply(seq_len(n), function(i) fun(M[i, cols]), "")
  full <- force_month || !is_half(ts)
  list(t15h = f(ts$hours, 1:15, sum_hm), t15c = f(ts$codes, 1:15, code_stat),
       tmh = if (full) f(ts$hours, 1:31, sum_hm) else rep("", n),
       tmc = if (full) f(ts$codes, 1:31, code_stat) else rep("", n))
}
fill_totals <- function(ts) { tt <- compute_totals(ts); ts[names(tt)] <- tt; ts }
check_ts <- function(ts) {
  calc <- compute_totals(ts, force_month = TRUE); half <- is_half(ts)
  lab <- c(t15h = "Итого часов с 1 по 15", t15c = "Итого дней с 1 по 15",
           tmh = "Всего часов за месяц", tmc = "Всего дней за месяц")
  out <- list()
  for (i in seq_len(nrow(ts$info))) for (f in names(lab)) {
    found <- ts[[f]][i]; expd <- calc[[f]][i]
    if (half && f %in% c("tmh", "tmc") && found == "") next
    same <- if (f %in% c("t15h", "tmh")) {
      a <- parse_hm(found); b <- parse_hm(expd)
      (found == "" || !is.na(a)) && (if (is.na(a)) 0L else a) == (if (is.na(b)) 0L else b)
    } else norm_stat(found) == norm_stat(expd)
    if (!same) out[[length(out) + 1]] <- data.frame(
      i = i, field = f, fio = ts$info$fio[i], what = lab[[f]],
      found = if (found == "") "(пусто)" else found,
      expected = if (expd == "") "(пусто)" else expd, stringsAsFactors = FALSE)
  }
  if (length(out)) do.call(rbind, out)
  else data.frame(i = integer(0), field = character(0), fio = character(0), what = character(0),
                  found = character(0), expected = character(0), stringsAsFactors = FALSE)
}

# ---------- Таблица для интерфейса ----------
ts_display <- function(ts) {
  n <- nrow(ts$info); nd <- ndays(ts$year, ts$month)
  i <- rep(seq_len(n), each = 2); top <- rep(c(TRUE, FALSE), n)
  pick <- function(a, b) ifelse(top, a[i], b[i])
  d <- data.frame(fio = ifelse(top, ts$info$fio[i], ""), tab = ifelse(top, ts$info$tabnum[i], ""),
                  pos = ifelse(top, ts$info$position[i], ""), stringsAsFactors = FALSE)
  for (k in 1:15) d[[as.character(k)]] <- pick(ts$hours[, k], ts$codes[, k])
  d[["t15"]] <- pick(ts$t15h, ts$t15c)
  for (k in 16:nd) d[[as.character(k)]] <- pick(ts$hours[, k], ts$codes[, k])
  d[["tm"]] <- pick(ts$tmh, ts$tmc)
  d
}
ts_dt <- function(ts, editable = FALSE) {
  d <- ts_display(ts); nd <- ndays(ts$year, ts$month)
  wd <- WD[wday(as.Date(sprintf("%d-%02d-%02d", ts$year, ts$month, 1:nd)), week_start = 1)]
  lab <- paste(1:nd, wd)
  cn <- c("ФИО", "Таб. №", "Должность", lab[1:15], "Итого 1–15", lab[16:nd], "Всего за месяц")
  datatable(d, rownames = FALSE, colnames = cn, selection = "none", class = "compact cell-border",
            editable = if (editable) list(target = "cell", disable = list(columns = 0:2)) else FALSE,
            options = list(paging = FALSE, scrollX = TRUE, dom = "t", ordering = FALSE,
                           columnDefs = list(list(className = "dt-center", targets = 3:(ncol(d) - 1))))) |>
    formatStyle(as.character(which(wd %in% c("Сб", "Вс"))), backgroundColor = "#f1f4f8") |>
    formatStyle(c("t15", "tm"), fontWeight = "bold", backgroundColor = "#e3edf7") |>
    formatStyle("fio", `white-space` = "nowrap")
}
apply_edit <- function(ts, info) {            # правка ячейки табеля (2 строки на сотрудника)
  nd <- ndays(ts$year, ts$month)
  r <- info$row; j <- info$col                # j считается с 0
  i <- (r + 1) %/% 2; top <- r %% 2 == 1
  v <- trimws(as.character(info$value)); err <- NULL
  is_total <- j %in% c(18, nd + 4)
  if (top) {
    if (v != "") {
      mins <- parse_hm(v)
      if (is.na(mins)) err <- "Время вводится в формате Ч,ММ (минуты от 00 до 59), например 7,15"
      else v <- fmt_min(mins)
    }
  } else if (!is_total) v <- norm_code(v)
  if (is.null(err)) {
    if (j == 18) ts[[if (top) "t15h" else "t15c"]][i] <- v
    else if (j == nd + 4) ts[[if (top) "tmh" else "tmc"]][i] <- v
    else {
      day <- if (j <= 17) j - 2 else j - 3
      if (top) ts$hours[i, day] <- v else ts$codes[i, day] <- v
    }
  }
  list(ts = ts, err = err)
}

# ---------- Excel ----------
read_ts_xlsx <- function(path) {
  raw <- suppressMessages(read_excel(path, sheet = 1, col_names = FALSE, col_types = "text",
                                     range = cell_limits(c(1, 1), c(NA, NA)), .name_repair = "minimal"))
  m <- as.matrix(raw); dimnames(m) <- NULL
  m[is.na(m)] <- ""; m <- trimws(m)
  num <- suppressWarnings(matrix(as.numeric(m), nrow(m)))
  dayrow <- 0
  for (r in seq_len(nrow(m))) if (all(1:28 %in% num[r, ])) { dayrow <- r; break }
  if (!dayrow) stop("не найдена строка с числами месяца (1…31)")
  dcol <- match(1:31, num[dayrow, ])
  hdr <- m[max(1, dayrow - 3):dayrow, , drop = FALSE]
  fc <- function(p, default) {
    w <- which(apply(hdr, 2, function(z) any(grepl(p, z))))
    if (length(w)) w[1] else default
  }
  c15 <- fc("того", dcol[15] + 1); cM <- fc("сего", max(dcol, na.rm = TRUE) + 1)
  cF <- fc("амилия", 1); cT <- fc("четный", 2); cP <- fc("олжность", 3)
  rows <- integer(0); r <- dayrow + 1
  while (r < nrow(m)) {
    f <- m[r, cF]
    if (grepl("^(Ответственный|Исполнитель)", f)) break
    if (f != "" && is.na(suppressWarnings(as.numeric(f)))) { rows <- c(rows, r); r <- r + 2 } else r <- r + 1
  }
  n <- length(rows)
  if (!n) stop("не найдены строки сотрудников")
  get <- function(rr) {
    out <- matrix("", length(rr), 31); ok <- !is.na(dcol)
    out[, ok] <- m[rr, dcol[ok], drop = FALSE]; out
  }
  nice <- function(x) { v <- parse_hm(x); x[!is.na(v)] <- fmt_min(v[!is.na(v)]); x }
  two <- function(cc) ifelse(m[rows, cc] != "", m[rows, cc], m[rows + 1, cc])
  codes <- get(rows + 1); codes[] <- norm_code(codes)
  list(year = year(Sys.Date()), month = month(Sys.Date()),
       info = data.frame(fio = m[rows, cF], tabnum = two(cT), position = two(cP), stringsAsFactors = FALSE),
       hours = nice(get(rows)), codes = codes,
       t15h = nice(m[rows, c15]), t15c = m[rows + 1, c15],
       tmh = nice(m[rows, cM]), tmc = m[rows + 1, cM],
       pos = list(rows = rows, c15 = c15, cM = cM))
}
mark_errors <- function(wb, P, errs) {        # жёлтая заливка ошибочных итогов
  if (is.null(errs) || !nrow(errs)) return(invisible())
  yel <- createStyle(fgFill = "#FFFF00")
  for (k in seq_len(nrow(errs))) {
    f <- errs$field[k]
    addStyle(wb, 1, yel, rows = P$rows[errs$i[k]] + (f %in% c("t15c", "tmc")),
             cols = if (f %in% c("t15h", "t15c")) P$c15 else P$cM, stack = TRUE)
  }
}
write_totals <- function(wb, P, ts) {         # запись итогов в загруженный файл
  put <- function(v, r, cc, hm) {
    if (v == "") return()
    writeData(wb, 1, if (hm) hm_num(v) else v, startCol = cc, startRow = r, colNames = FALSE)
  }
  for (i in seq_along(P$rows)) {
    put(ts$t15h[i], P$rows[i], P$c15, TRUE); put(ts$t15c[i], P$rows[i] + 1, P$c15, FALSE)
    put(ts$tmh[i],  P$rows[i], P$cM,  TRUE); put(ts$tmc[i],  P$rows[i] + 1, P$cM,  FALSE)
  }
}
build_wb <- function(ts, errs = NULL) {       # табель подразделения "с нуля"
  wb <- createWorkbook(); addWorksheet(wb, "Табель")
  n <- nrow(ts$info); nd <- ndays(ts$year, ts$month)
  P <- list(rows = 13 + 2 * (seq_len(n) - 1), c15 = 19, cM = 36)
  last <- 12 + 2 * n
  w1 <- function(x, r, cc) writeData(wb, 1, x, startCol = cc, startRow = r, colNames = FALSE)
  wr <- function(x, r, cc) writeData(wb, 1, as.data.frame(t(x)), startCol = cc, startRow = r, colNames = FALSE)
  w1("Т А Б Е Л Ь  №", 1, 1); w1("учета использования рабочего времени", 2, 1)
  w1(sprintf("за период с 1 по %d %s %d г.", if (is_half(ts)) 15 else nd, MONTHS_GEN[ts$month], ts$year), 4, 1)
  for (r in c(1, 2, 4)) mergeCells(wb, 1, cols = 1:36, rows = r)
  addStyle(wb, 1, createStyle(halign = "center", textDecoration = "bold"), rows = 1:4, cols = 1, gridExpand = TRUE)
  w1("Учреждение", 5, 1); w1("Структурное подразделение", 6, 1); w1("Вид табеля: первичный", 7, 1)
  w1(paste("Дата формирования документа:", format(Sys.Date(), "%d.%m.%Y")), 8, 1)
  wr(c("Фамилия, имя, отчество", "Учетный номер", "Должность (профессия)"), 10, 1)
  w1("Числа месяца", 10, 4)
  wr(1:15, 11, 4);  w1("Итого дней (часов) явок (неявок) с 1 по 15", 11, 19)
  wr(16:31, 11, 20); w1("Всего дней (часов) явок (неявок) за месяц", 11, 36)
  wr(1:36, 12, 1)
  for (cc in 1:3) mergeCells(wb, 1, cols = cc, rows = 10:11)
  mergeCells(wb, 1, cols = 4:36, rows = 10)
  for (i in seq_len(n)) {
    r <- P$rows[i]
    wr(unlist(ts$info[i, ]), r, 1)
    for (cc in 1:3) mergeCells(wb, 1, cols = cc, rows = r:(r + 1))
    wr(hm_num(ts$hours[i, 1:15]), r, 4);  wr(hm_num(ts$hours[i, 16:31]), r, 20)
    wr(ts$codes[i, 1:15], r + 1, 4);      wr(ts$codes[i, 16:31], r + 1, 20)
    wr(hm_num(ts$t15h[i]), r, 19);        wr(ts$t15c[i], r + 1, 19)
    wr(hm_num(ts$tmh[i]), r, 36);         wr(ts$tmc[i], r + 1, 36)
  }
  addStyle(wb, 1, createStyle(border = "TopBottomLeftRight", halign = "center", valign = "center",
                              wrapText = TRUE, fontSize = 9),
           rows = 10:last, cols = 1:36, gridExpand = TRUE)
  setColWidths(wb, 1, cols = 1:36, widths = c(28, 9, 14, rep(5, 15), 13, rep(5, 16), 13))
  setRowHeights(wb, 1, rows = 11, heights = 64)
  w1("Ответственный исполнитель ____________ / ____________", last + 2, 1)
  w1("Исполнитель ____________ / ____________", last + 4, 1)
  pageSetup(wb, 1, orientation = "landscape", fitToWidth = TRUE)
  mark_errors(wb, P, errs)
  wb
}

# ---------- Интерфейс ----------
css <- "
body{background:#f4f6f9}
.navbar{box-shadow:0 2px 6px rgba(0,0,0,.15)}
.box{background:#fff;border-radius:10px;padding:18px 20px;margin-bottom:18px;box-shadow:0 1px 4px rgba(0,0,0,.08)}
.box h4{color:#1f4e79;margin-bottom:14px;font-weight:600}
.btn{margin:0 6px 8px 0}
table.dataTable{font-size:13px}
.photo{width:190px;border-radius:10px;box-shadow:0 1px 6px rgba(0,0,0,.25)}
"
box <- function(title, ...) div(class = "box", h4(title), ...)
month_in <- function(id) selectInput(id, "Месяц", setNames(1:12, MONTHS), selected = month(Sys.Date()))
year_in  <- function(id) numericInput(id, "Год", year(Sys.Date()), min = 1990, max = 2100, step = 1)
err_dt <- function(e) {
  validate(need(!is.null(e), "Проверка ещё не запускалась."))
  validate(need(nrow(e) > 0, "Расхождений не найдено: все итоги верны."))
  datatable(e[, c("fio", "what", "found", "expected")], rownames = FALSE, selection = "none",
            colnames = c("Сотрудник", "Показатель", "В табеле", "Должно быть"),
            options = list(dom = "t", paging = FALSE, ordering = FALSE))
}

ui <- navbarPage(
  title = "Табель учёта рабочего времени",
  theme = bs_theme(version = 5, primary = "#1f4e79", base_font = font_google("Roboto")),
  header = tags$head(tags$style(HTML(css))),
  
  tabPanel("Состав подразделения",
           box("Сотрудники (двойной щелчок по ячейке — редактирование)", DTOutput("emp_tbl")),
           fluidRow(
             column(7, box("Добавить сотрудника",
                           fluidRow(column(5, textInput("n_fio", "ФИО")), column(2, textInput("n_tab", "Таб. №")),
                                    column(2, textInput("n_pos", "Должность")),
                                    column(3, dateInput("n_hire", "Дата приёма", format = "dd.mm.yyyy", language = "ru", weekstart = 1))),
                           tags$label("Расписание: часы Ч,ММ или В (выходной)"),
                           do.call(splitLayout, lapply(1:7, function(k)
                             textInput(paste0("n_d", k), WD[k], if (k < 6) "8,00" else "В"))),
                           textInput("n_vac", "Отпуска на год: дд.мм-дд.мм[, дд.мм-дд.мм]", placeholder = "01.07-14.07, 05.10-18.10", width = "100%"),
                           actionButton("add_btn", "Добавить", class = "btn-primary"))),
             column(5, box("Увольнение / перевод",
                           selectInput("fire_id", "Сотрудник", NULL),
                           dateInput("fire_date", "Последний день работы", format = "dd.mm.yyyy", language = "ru", weekstart = 1),
                           actionButton("fire_btn", "Уволить", class = "btn-warning"),
                           actionButton("del_btn", "Удалить запись полностью", class = "btn-outline-danger")))
           )),
  
  tabPanel("Редактирование и расчёт табеля",
           box("Параметры",
               fluidRow(column(2, month_in("m2")), column(2, year_in("y2")),
                        column(2, radioButtons("week", "Рабочая неделя", c("5-дневная" = "5", "6-дневная" = "6"))),
                        column(2, radioButtons("period", "Период", c("весь месяц" = "full", "с 1 по 15" = "half"))),
                        column(4, textInput("hol", "Праздничные дни (дд.мм через запятую)", HOLIDAYS, width = "100%"))),
               actionButton("gen2", "Сформировать по составу подразделения", class = "btn-primary"),
               actionButton("fill2", "Заполнить итоги", class = "btn-success"),
               actionButton("check2", "Проверить итоги", class = "btn-warning"),
               actionButton("save2", "Сохранить в БД", class = "btn-secondary"),
               downloadButton("dl_fill2", "Скачать заполненный .xlsx"),
               downloadButton("dl_chk2", "Скачать .xlsx с подсветкой ошибок")),
           box("Табель (верхняя строка — часы, нижняя — коды; ячейки редактируются)", DTOutput("ts2")),
           box("Результаты проверки", DTOutput("err2"))),
  
  tabPanel("БД табелей",
           box("Сохранённые табели (выделите одну или несколько строк)", DTOutput("db_tbl"),
               downloadButton("dl_db", "Выгрузить выбранные"),
               actionButton("db_del", "Удалить выбранные", class = "btn-outline-danger")),
           box("Просмотр выбранного табеля", DTOutput("db_view"))),
  
  tabPanel("Обработка произвольного табеля",
           box("Загрузка файла",
               fluidRow(column(5, fileInput("file4", "Файл табеля (.xlsx)", accept = ".xlsx", buttonLabel = "Выбрать…",
                                            placeholder = "файл не выбран")),
                        column(2, month_in("m4")), column(2, year_in("y4"))),
               actionButton("fill4", "Заполнить итоги", class = "btn-success"),
               actionButton("check4", "Проверить итоги", class = "btn-warning"),
               downloadButton("dl_fill4", "Скачать заполненный .xlsx"),
               downloadButton("dl_chk4", "Скачать .xlsx с подсветкой ошибок")),
           box("Загруженный табель", DTOutput("ts4")),
           box("Результаты проверки", DTOutput("err4"))),
  
  tabPanel("Помощь", box("Инструкция пользователя", HTML("
    <p><b>Состав подразделения.</b> Список сотрудников с графиком, отпусками и статусом. Данные правятся двойным щелчком
    по ячейке. Ниже — формы добавления и увольнения. После даты увольнения и до даты приёма дни в табеле остаются пустыми.</p>
    <p><b>Редактирование и расчёт табеля.</b> Выберите месяц и год. Кнопка «Сформировать по составу» строит табель по
    графикам, отпускам и праздникам. Отдельные ячейки можно исправить вручную (больничный, прогул и т. п.).
    «Заполнить итоги» считает столбцы «Итого 1–15» и «Всего за месяц», «Проверить итоги» сверяет введённые итоги с расчётом.
    «Сохранить в БД» записывает табель в базу.</p>
    <p><b>БД табелей.</b> Список сохранённых табелей, просмотр и выгрузка (один файл — .xlsx, несколько — .zip).</p>
    <p><b>Обработка произвольного табеля.</b> Загрузите .xlsx по форме 0504421, укажите месяц и год. Можно заполнить итоги
    или проверить уже заполненные; в файле проверки ошибочные итоги выделены жёлтым.</p>
    <h5>Коды</h5>
    <ul><li><b>Ф</b> — рабочий день (явка);</li><li><b>В</b> — выходной;</li><li><b>О</b> — отпуск;</li>
    <li>пустая ячейка — сотрудник не состоял в трудовых отношениях;</li><li>допускаются и другие коды (Б, А, К …).</li></ul>
    <p>В итогах считаются все коды, кроме «В» и пустых, в виде <code>О-13, Ф-10</code>.</p>
    <h5>Время</h5>
    <p>Формат <code>Ч,ММ</code>: <code>7,15</code> — это 7 часов 15 минут. Вместо запятой допустима точка.
    Часы и минуты суммируются раздельно, каждые 60 минут переходят в 1 час.</p>
    <h5>Отпуска</h5>
    <p>Шаблон <code>дд.мм-дд.мм[, дд.мм-дд.мм]</code>. Пустое поле — без отпуска; <code>01.07-14.07</code> — один отпуск;
    <code>10.05-23.05, 05.10-18.10</code> — два.</p>
    <h5>Приоритет заполнения дня</h5>
    <p>не работает (пусто) → отпуск (О) → праздник или выходной по 5/6-дневной неделе (В) → личное расписание (Ф или В).</p>"))),
  
  tabPanel("О программе",
           box("О разработчике",
               fluidRow(
                 column(3, tags$img(src = "photo.jpg", class = "photo", alt = "Фото")),
                 column(9, HTML("
          <p><b>Студент:</b> Петренко Его Константинович</p>
          <p><b>Группа:</b> ББ-409</p>
          <p><b>Контакты:</b> egor.petrenko.2020@mail.ru</p>
          <p><b>Технологии:</b> язык R, фреймворк Shiny; bslib (оформление, Bootstrap 5), DT (интерактивные таблицы),
          readxl и openxlsx (чтение и запись .xlsx), lubridate (календарь), HTML и CSS.</p>
          <p>Курсовая работа по дисциплине «Прикладные информационные технологии».</p>")))))
)

# ---------- Сервер ----------
server <- function(input, output, session) {
  note <- function(msg, type = "message") showNotification(msg, type = type, duration = 6)
  
  # --- 1. Состав ---
  emp <- reactiveVal(load_emp()); etick <- reactiveVal(0)
  set_emp <- function(e) { emp(e); save_emp(e); etick(isolate(etick()) + 1) }
  output$emp_tbl <- renderDT({
    etick(); e <- emp()
    d <- e[, EMP_COLS]
    d$status <- ifelse(e$fire == "", "работает", paste("уволен, последний день", e$fire))
    datatable(d, rownames = FALSE, selection = "none", class = "compact cell-border",
              colnames = c("ФИО", "Таб. №", "Должность", "Дата приёма", WD, "Отпуска", "Последний день работы", "Статус"),
              editable = list(target = "cell", disable = list(columns = 13)),
              options = list(paging = FALSE, scrollX = TRUE, dom = "t", ordering = FALSE))
  })
  observeEvent(input$emp_tbl_cell_edit, {
    info <- input$emp_tbl_cell_edit; e <- emp()
    col <- EMP_COLS[info$col + 1]; v <- trimws(as.character(info$value)); err <- NULL
    if (col %in% paste0("d", 1:7)) {
      v2 <- norm_sched(v)
      if (is.na(v2)) err <- "Расписание: часы в формате Ч,ММ (например 8,00) или В" else v <- v2
    } else if (col == "vac") { p <- parse_vac(v); if (!p$ok) err <- p$msg }
    else if (col == "hire" && !valid_date(v)) err <- "Дата приёма: формат дд.мм.гггг"
    else if (col == "fire" && v != "" && !valid_date(v)) err <- "Последний день работы: дд.мм.гггг или пусто"
    else if (col == "fio" && v == "") err <- "ФИО не может быть пустым"
    if (is.null(err)) { e[info$row, col] <- v; set_emp(e) } else { note(err, "error"); etick(etick() + 1) }
  })
  observeEvent(input$add_btn, {
    e <- emp()
    sch <- vapply(1:7, function(k) norm_sched(input[[paste0("n_d", k)]]), "")
    p <- parse_vac(input$n_vac)
    if (trimws(input$n_fio) == "") return(note("Укажите ФИО", "error"))
    if (length(input$n_hire) == 0 || is.na(input$n_hire)) return(note("Укажите дату приёма", "error"))
    if (anyNA(sch)) return(note(paste("Ошибка в расписании:", paste(WD[is.na(sch)], collapse = ", "),
                                      "— нужно Ч,ММ или В"), "error"))
    if (!p$ok) return(note(p$msg, "error"))
    new <- data.frame(id = as.character(max(c(0L, as.integer(e$id))) + 1L), fio = trimws(input$n_fio),
                      tabnum = trimws(input$n_tab), position = trimws(input$n_pos),
                      hire = format(input$n_hire, "%d.%m.%Y"), fire = "",
                      d1 = sch[1], d2 = sch[2], d3 = sch[3], d4 = sch[4], d5 = sch[5], d6 = sch[6], d7 = sch[7],
                      vac = trimws(input$n_vac), stringsAsFactors = FALSE)
    set_emp(rbind(e, new[, names(e)]))
    updateTextInput(session, "n_fio", value = ""); updateTextInput(session, "n_tab", value = "")
    updateTextInput(session, "n_vac", value = "")
    note("Сотрудник добавлен. Чтобы он попал в табель, нажмите «Сформировать по составу».")
  })
  observe({ e <- emp(); updateSelectInput(session, "fire_id", choices = setNames(e$id, e$fio)) })
  observeEvent(input$fire_btn, {
    e <- emp(); k <- match(input$fire_id, e$id)
    if (is.na(k) || length(input$fire_date) == 0) return()
    e$fire[k] <- format(input$fire_date, "%d.%m.%Y"); set_emp(e)
    note("Статус обновлён. Пересоздайте табель, чтобы очистить дни после увольнения.")
  })
  observeEvent(input$del_btn, {
    e <- emp(); k <- match(input$fire_id, e$id)
    if (!is.na(k)) set_emp(e[-k, , drop = FALSE])
  })
  
  # --- 2. Табель подразделения ---
  cur <- reactiveVal(NULL); errs2 <- reactiveVal(NULL); tick2 <- reactiveVal(0); dbtick <- reactiveVal(0)
  ok_ym <- function(y) isTRUE(is.finite(y) && y >= 1990 && y <= 2100)
  make_ts <- function() gen_ts(isolate(emp()), as.integer(input$y2), as.integer(input$m2),
                               six = input$week == "6", hol = parse_hol(input$hol), half = input$period == "half")
  observeEvent(list(input$m2, input$y2), {
    req(ok_ym(input$y2))
    f <- ts_file(as.integer(input$y2), as.integer(input$m2))
    cur(if (file.exists(f)) readRDS(f) else make_ts()); errs2(NULL)
  })
  observeEvent(input$gen2,  { req(ok_ym(input$y2)); cur(make_ts()); errs2(NULL) })
  observeEvent(input$fill2, { req(cur()); cur(fill_totals(cur())); errs2(NULL); note("Итоги рассчитаны") })
  observeEvent(input$check2, {
    req(cur()); e <- check_ts(cur()); errs2(e)
    note(if (nrow(e)) paste("Найдено расхождений:", nrow(e)) else "Ошибок нет", if (nrow(e)) "warning" else "message")
  })
  observeEvent(input$save2, {
    req(cur()); saveRDS(cur(), ts_file(cur()$year, cur()$month)); dbtick(dbtick() + 1)
    note("Табель сохранён в БД")
  })
  observeEvent(input$ts2_cell_edit, {
    r <- apply_edit(cur(), input$ts2_cell_edit)
    if (!is.null(r$err)) note(r$err, "error")
    cur(r$ts); tick2(tick2() + 1)
  })
  output$ts2 <- renderDT({
    tick2(); ts <- cur(); req(ts)
    validate(need(nrow(ts$info) > 0, "В этом месяце нет работающих сотрудников."))
    ts_dt(ts, editable = TRUE)
  })
  output$err2 <- renderDT(err_dt(errs2()))
  fname2 <- function(suffix) sprintf("tabel_%d_%02d%s.xlsx", cur()$year, cur()$month, suffix)
  output$dl_fill2 <- downloadHandler(
    filename = function() fname2(""),
    content = function(file) saveWorkbook(build_wb(fill_totals(cur())), file, overwrite = TRUE))
  output$dl_chk2 <- downloadHandler(
    filename = function() fname2("_check"),
    content = function(file) saveWorkbook(build_wb(cur(), check_ts(cur())), file, overwrite = TRUE))
  
  # --- 3. БД табелей ---
  db_list <- reactive({
    dbtick()
    f <- list.files(DATA_DIR, "^tabel_\\d{4}_\\d{2}\\.rds$", full.names = TRUE)
    if (!length(f)) return(data.frame(file = character(0), y = integer(0), m = integer(0), per = character(0),
                                      n = integer(0), saved = character(0), stringsAsFactors = FALSE))
    y <- as.integer(substr(basename(f), 7, 10)); m <- as.integer(substr(basename(f), 12, 13))
    data.frame(file = f, y = y, m = m, per = paste(MONTHS[m], y),
               n = unname(vapply(f, function(p) nrow(readRDS(p)$info), 1L)),
               saved = format(file.mtime(f), "%d.%m.%Y %H:%M"), stringsAsFactors = FALSE)
  })
  output$db_tbl <- renderDT(datatable(db_list()[, c("per", "n", "saved")], rownames = FALSE,
                                      colnames = c("Период", "Сотрудников", "Сохранён"), selection = "multiple",
                                      options = list(dom = "t", paging = FALSE, language = list(emptyTable = "Сохранённых табелей пока нет"))))
  output$db_view <- renderDT({
    s <- input$db_tbl_rows_selected
    validate(need(length(s) > 0, "Выберите табель в списке."))
    f <- db_list()$file[tail(s, 1)]; req(!is.na(f), file.exists(f))
    ts_dt(readRDS(f))
  })
  output$dl_db <- downloadHandler(
    filename = function() {
      s <- input$db_tbl_rows_selected
      if (length(s) == 1) sprintf("tabel_%d_%02d.xlsx", db_list()$y[s], db_list()$m[s]) else "tabeli.zip"
    },
    content = function(file) {
      s <- input$db_tbl_rows_selected; req(length(s) > 0)
      d <- db_list()[s, ]
      if (nrow(d) == 1) saveWorkbook(build_wb(readRDS(d$file)), file, overwrite = TRUE)
      else {
        tmp <- file.path(tempdir(), sprintf("tabel_%d_%02d.xlsx", d$y, d$m))
        for (k in seq_along(tmp)) saveWorkbook(build_wb(readRDS(d$file[k])), tmp[k], overwrite = TRUE)
        zip::zipr(file, tmp)
      }
    })
  observeEvent(input$db_del, {
    s <- input$db_tbl_rows_selected; req(length(s) > 0)
    file.remove(db_list()$file[s]); dbtick(dbtick() + 1)
  })
  
  # --- 4. Произвольный табель ---
  up <- reactiveVal(NULL); upv <- reactiveVal(NULL); errs4 <- reactiveVal(NULL)
  observeEvent(input$file4, {
    ts <- tryCatch(read_ts_xlsx(input$file4$datapath),
                   error = function(e) { note(paste("Ошибка чтения файла:", conditionMessage(e)), "error"); NULL })
    req(ts); up(ts); upv(ts); errs4(NULL)
    note(paste("Загружено сотрудников:", nrow(ts$info)))
  })
  observeEvent(input$fill4, { req(up()); upv(fill_totals(up())); errs4(NULL); note("Итоги рассчитаны") })
  observeEvent(input$check4, {
    req(up(), ok_ym(input$y4)); ts <- up(); upv(ts)
    nd <- ndays(as.integer(input$y4), as.integer(input$m4))
    if (nd < 31 && any(ts$codes[, (nd + 1):31] != "" | ts$hours[, (nd + 1):31] != ""))
      note(sprintf("Внимание: заполнены дни после %d-го числа, которых нет в выбранном месяце", nd), "warning")
    e <- check_ts(ts); errs4(e)
    note(if (nrow(e)) paste("Найдено расхождений:", nrow(e)) else "Ошибок нет", if (nrow(e)) "warning" else "message")
  })
  output$ts4 <- renderDT({
    ts <- upv(); validate(need(!is.null(ts), "Загрузите файл табеля."))
    req(ok_ym(input$y4))
    ts$year <- as.integer(input$y4); ts$month <- as.integer(input$m4)
    ts_dt(ts)
  })
  output$err4 <- renderDT(err_dt(errs4()))
  output$dl_fill4 <- downloadHandler(
    filename = function() "tabel_filled.xlsx",
    content = function(file) {
      req(up()); wb <- loadWorkbook(input$file4$datapath)
      write_totals(wb, up()$pos, fill_totals(up()))
      saveWorkbook(wb, file, overwrite = TRUE)
    })
  output$dl_chk4 <- downloadHandler(
    filename = function() "tabel_check.xlsx",
    content = function(file) {
      req(up()); wb <- loadWorkbook(input$file4$datapath)
      mark_errors(wb, up()$pos, check_ts(up()))
      saveWorkbook(wb, file, overwrite = TRUE)
    })
}

shinyApp(ui, server)
