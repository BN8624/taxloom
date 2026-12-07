//! 결과 엑셀을 만든다. 원본 `Output` 클래스처럼 양식(template.xlsx)의 XML에 값과 수식을 채운다.
//!
//! - 반기 신고: 반기별 시트. 월별 내역(7~12, 14~19행), 반기 소계(13·20행), 총계(21행), 연말 조정(22~27행)
//! - 월별 신고: 월별 시트. 반기 소계 없이 1~12월(7~18행), 총계(19행), 연말 조정(20~25행)
//! - 표는 귀속월 기준이다(귀속과 지급이 다른 사업·기타소득과 익월지급 급여는 귀속월 행, 4행 전년도 귀속분).
//!   원천징수이행상황신고서만 지급월 기준이라 대조할 건을 작성 안내에 적는다.
//! - 표 아래 두 행을 비우고 중도퇴사자 목록(퇴사월·성명, 퇴직금·세액, 월계·반기 계)
//! - 작성 안내 시트: 집계 기준과 확인 사항

use std::collections::HashMap;
use std::io::{Read, Write};
use std::path::Path;
use std::sync::LazyLock;

use chrono::Datelike;
use regex::Regex;

use crate::ledger::{Exit, Ledger};
use crate::source::{Sheet, col_index, col_name, num};
use crate::xml::{self, Element, Node};

/// 작성 안내에서 실물과 대조할 사원 줄의 제목
pub const REVIEW_KEY: &str = "확인할 사원";
/// 작성 안내에서 자료를 확인할 점(앱 요약 화면에도 같은 줄을 보인다)
pub const CHECK_KEY: &str = "확인 사항";

const TEMPLATE: &[u8] = include_bytes!("../assets/template.xlsx");
const REL_NS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const MAIN_NS: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const WORKSHEET_TYPE: &str = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml";

/// 모든 달(반기)이 채워져야 합계를 내는 열. 나머지는 빈칸을 0으로 보고 더한다.
fn missing(c: usize) -> bool {
    matches!(c, 2 | 4..=7 | 9..=24)
}

fn col(c: usize) -> String {
    col_name(c as u32)
}

/// `XmlConvert.ToString(double)`과 같은 최소 표기
fn fmt_width(w: f64) -> String {
    format!("{w}")
}

/// 양식의 회계 서식 스타일 번호(numFmt 41: 쉼표, 0은 -)
const AMOUNT_STYLE: u32 = 4;
/// 양식에서 인원수 열(B·G·M·Q·U의 월·반기·총계 행)만 쓰는 스타일 번호
const COUNT_STYLE: usize = 3;
/// 회계 서식(쉼표, 0은 -). 금액 열과 표 아래 인원 칸이 이미 쓰는 서식이다.
const ACCOUNTING_FORMAT: u32 = 41;

/// 급여 열의 마지막(L열). 그 다음부터 일용직·사업소득·기타소득 열이다.
const SALARY_LAST_COL: usize = 12;
/// 익월지급에서 전년도 12월(귀속)을 적는 행(머리글 위)
const PRIOR_DECEMBER_ROW: usize = 4;

/// 표 마지막 행(계)과 중도퇴사자 목록 머리글 사이: 두 행을 비운다.
const EXITS_GAP: usize = 3;

/// 결과 시트의 행 배치. 반기 신고는 양식(반기별) 그대로, 월별 신고는 반기 소계(13·20행)를 뺀다.
#[derive(Clone, Copy)]
struct Layout {
    semiannual: bool,
    /// 익월지급(반기 신고만): 급여 열(A~L)은 귀속월 기준으로 4행 전년도 12월, 7~11행 1~5월, 12행 계,
    /// 13~18행 6~11월, 19행 계, 20행 12월, 21행 총계. 일용직·사업·기타소득은 양식 그대로(지급월 1~6월·7~12월)
    /// 두고 그 앞에 월 열을 하나 넣는다(M열, 원래 M~X열은 N~Y열로 밀린다).
    deferred: bool,
    /// 사업소득(Q~T열)을 귀속월 기준으로 놓는지. 귀속년월과 지급월이 다른 건이 있을 때다(같으면 지급월 =
    /// 귀속월이라 일용직과 같은 배치). 반기 신고는 급여 익월지급과 같은 행, 월별 신고는 7~18행 1~12월이고
    /// 둘 다 4행에 전년도 이전 귀속분을 둔다. 원천징수이행상황신고서만 지급월 기준이다.
    business: bool,
    /// 기타소득(U~X열)을 귀속월 기준으로 놓는지(사업소득과 따로 판단)
    other: bool,
}

/// 일용직·사업소득·기타소득 묶음의 첫 열(원래 양식 기준)
const GROUP_FIRST_COLS: [usize; 3] = [13, 17, 21];
const GROUP_NAMES: [&str; 3] = ["일용직", "사업소득", "기타소득"];

impl Layout {
    fn of(ledger: &Ledger) -> Self {
        let s = ledger.semiannual;
        Layout {
            semiannual: s,
            deferred: s && ledger.deferred,
            business: ledger.attributed[0].is_some(),
            other: ledger.attributed[1].is_some(),
        }
    }

    /// 열(c)이 귀속월 기준 배치(4행 전년도, 반기 신고면 1~5월, 계, 6~11월, 계, 12월, 총계)인지
    fn by_attribution(self, c: usize) -> bool {
        match c {
            ..=SALARY_LAST_COL => self.deferred,
            13..=16 => false,
            17..=20 => self.business,
            _ => self.other,
        }
    }

    /// 앞에 월 열을 넣을 묶음: (원래 첫 열, 귀속월 배치인지). 보이는 묶음 가운데 행의 월이 왼쪽 묶음
    /// (처음은 급여 A열)과 다른 곳에 넣는다.
    fn month_columns(self, ledger: &Ledger) -> Vec<(usize, bool)> {
        let mut out = Vec::new();
        if !self.semiannual {
            return out;
        }
        let mut left = self.deferred;
        for (g, &first) in GROUP_FIRST_COLS.iter().enumerate() {
            if !group_visible(ledger, g) {
                continue;
            }
            let here = self.by_attribution(first);
            if here != left {
                out.push((first, here));
            }
            left = here;
        }
        out
    }

    /// 익월지급 급여 열에서 귀속월의 행
    fn deferred_month_row(m: usize) -> usize {
        match m {
            1..=5 => m + 6,
            6..=11 => m + 7,
            _ => 20,
        }
    }

    /// 열(c)에 따라 월의 행. 반기 신고에서 귀속월 배치인 열(익월지급의 급여, 귀속과 지급이 다른 사업·기타소득)은
    /// 1~5월, 계, 6~11월, 계, 12월의 행이다. 월별 신고는 어느 열이든 7~18행 1~12월이다.
    fn month_row_in(self, m: usize, c: usize) -> usize {
        if self.semiannual && self.by_attribution(c) { Self::deferred_month_row(m) } else { self.month_row(m) }
    }

    /// 양식(반기별)의 행 번호를 이 시트의 행 번호로
    fn row(self, half_row: usize) -> usize {
        if self.semiannual || half_row < 13 {
            half_row
        } else if half_row < 20 {
            half_row - 1
        } else {
            half_row - 2
        }
    }

    fn month_row(self, m: usize) -> usize {
        self.row(if m <= 6 { m + 6 } else { m + 7 })
    }

    /// 월별 신고용으로 양식의 반기 소계 행(13·20행)을 지우고 아래 행을 당긴다.
    fn shape(self, ws: &mut Element) {
        if self.semiannual {
            return;
        }
        let grid = ws.child_mut("sheetData").expect("sheetData");
        grid.children.retain(|n| !matches!(n, Node::Element(e) if e.local() == "row" && matches!(row_no(e), 13 | 20)));
        for row in grid.elements_mut().filter(|e| e.local() == "row") {
            let dest = self.row(row_no(row) as usize);
            row.set_attr("r", dest);
            for c in row.elements_mut().filter(|e| e.local() == "c") {
                let name = col_name(col_index(c.attr("r").unwrap_or("")));
                c.set_attr("r", format!("{name}{dest}"));
            }
        }
    }
}

/// 묶음(0 일용직, 1 사업소득, 2 기타소득)의 열이 결과에 보이는지
fn group_visible(ledger: &Ledger, g: usize) -> bool {
    match g {
        0 => ledger.has_daily,
        1 => ledger.has_business,
        _ => ledger.has_other || (1..=12).any(|m| (21..=24).any(|c| ledger.v[m][c].is_some())),
    }
}

/// 월(0행은 전년도) 칸의 값. 귀속월 배치인 사업·기타소득 열은 귀속월로 모은 값이다.
fn value_at(ledger: &Ledger, layout: Layout, m: usize, c: usize) -> Option<i64> {
    if c >= 17
        && layout.by_attribution(c)
        && let Some(a) = &ledger.attributed[(c - 17) / 4]
    {
        return a.v[m][(c - 17) % 4];
    }
    ledger.v[m][c]
}

/// 월 열을 넣은 뒤 원래 열(c)의 열 이름
fn final_col(c: usize, inserted: &[(usize, bool)]) -> String {
    col(c + inserted.iter().filter(|(f, _)| *f <= c).count())
}

#[derive(Default)]
struct Writer {
    /// 이 시트에 넣은 값(열 너비 계산과 합계에 쓴다)
    numbers: HashMap<String, Option<i64>>,
}

/// `name` 자식 요소를 잠시 꺼낸다(돌려놓을 위치와 함께).
fn take_child(parent: &mut Element, name: &str) -> (usize, Element) {
    let pos = parent.position(name).unwrap_or_else(|| panic!("양식에 {name}이 없습니다"));
    let Node::Element(e) = std::mem::replace(&mut parent.children[pos], Node::Text(String::new())) else {
        unreachable!()
    };
    (pos, e)
}

fn row_no(e: &Element) -> u32 {
    e.attr("r").and_then(|r| r.parse().ok()).unwrap_or(0)
}

/// 주소의 셀 요소. 행·셀이 없으면 순서에 맞는 자리에 만든다.
fn cell<'a>(grid: &'a mut Element, address: &str) -> &'a mut Element {
    let c = col_index(address);
    let r: u32 = address.trim_start_matches(|ch: char| ch.is_alphabetic()).parse().expect("셀 주소");
    let row_pos =
        grid.children.iter().position(|n| matches!(n, Node::Element(e) if e.local() == "row" && row_no(e) == r));
    let row_pos = match row_pos {
        Some(p) => p,
        None => {
            let new_row = Node::Element(Element::new("row").with_attr("r", r));
            match grid
                .children
                .iter()
                .position(|n| matches!(n, Node::Element(e) if e.local() == "row" && row_no(e) > r))
            {
                Some(after) => {
                    grid.children.insert(after, new_row);
                    after
                }
                None => {
                    grid.children.push(new_row);
                    grid.children.len() - 1
                }
            }
        }
    };
    let Node::Element(row) = &mut grid.children[row_pos] else { unreachable!() };
    let cell_pos = row
        .children
        .iter()
        .position(|n| matches!(n, Node::Element(e) if e.local() == "c" && e.attr("r") == Some(address)));
    let cell_pos = match cell_pos {
        Some(p) => p,
        None => {
            let new_cell = Node::Element(Element::new("c").with_attr("r", address));
            let after = row.children.iter().position(
                |n| matches!(n, Node::Element(e) if e.local() == "c" && col_index(e.attr("r").unwrap_or("")) > c),
            );
            match after {
                Some(p) => {
                    row.children.insert(p, new_cell);
                    p
                }
                None => {
                    row.children.push(new_cell);
                    row.children.len() - 1
                }
            }
        }
    };
    let Node::Element(cell) = &mut row.children[cell_pos] else { unreachable!() };
    cell
}

impl Writer {
    /// 값과 수식을 넣는다. 값 없이 수식만 있으면 문자열 결과(빈칸)로 둔다.
    fn put(&mut self, grid: &mut Element, a: &str, val: Option<i64>, formula: Option<&str>) {
        let c = cell(grid, a);
        c.remove_nodes();
        if formula.is_some() && val.is_none() {
            c.set_attr("t", "str");
        } else {
            c.remove_attr("t");
        }
        if let Some(f) = formula {
            c.push(Element::new("f").with_text(f));
        }
        if let Some(v) = val {
            c.push(Element::new("v").with_text(&v.to_string()));
        } else if formula.is_some() {
            c.push(Element::new("v").with_text(""));
        }
        self.numbers.insert(a.to_string(), val);
    }

    fn get(&self, a: &str) -> Option<i64> {
        self.numbers.get(a).copied().flatten()
    }

    /// 합계. `required`개 이상 채워졌을 때만 값을 내고, 수식도 같은 조건을 건다(0이면 조건 없음).
    fn sum(&mut self, grid: &mut Element, dest: &str, args: &str, refs: &[String], required: usize) {
        let count = refs.iter().filter(|x| self.get(x).is_some()).count();
        let val = (count >= required).then(|| refs.iter().map(|x| self.get(x).unwrap_or(0)).sum());
        let sum = format!("SUM({args})");
        let f = if required == 0 { sum } else { format!("IF(COUNT({args})={required},{sum},\"\")") };
        self.put(grid, dest, val, Some(&f));
    }

    /// 월 칸 하나. 급여 소득세·지방세(E·F)는 월 세목 합계에서 퇴사 환급(I·J)을 뺀 수식이다.
    fn month_cell(&mut self, grid: &mut Element, ledger: &Ledger, layout: Layout, m: usize, c: usize, row: usize) {
        let mut formula = None;
        if (c == 5 || c == 6)
            && let Some(net) = ledger.net[m][c - 5]
        {
            let exit_cell = format!("{}{row}", col(c + 4));
            formula = Some(format!("IF(ISNUMBER({exit_cell}),{net}-{exit_cell},\"\")"));
        }
        self.put(grid, &format!("{}{row}", col(c)), value_at(ledger, layout, m, c), formula.as_deref());
    }

    /// 익월지급의 급여 열: 4행 전년도 12월(귀속)과 A열 월 이름(1~5, 계, 6~11, 계, 12)
    fn deferred_rows(&mut self, grid: &mut Element, ledger: &Ledger, layout: Layout) {
        let row = PRIOR_DECEMBER_ROW;
        self.put(grid, &format!("A{row}"), Some(12), None);
        for c in 2..=SALARY_LAST_COL {
            if c != 4 {
                self.month_cell(grid, ledger, layout, 0, c, row);
            }
        }
        for c in 1..=SALARY_LAST_COL {
            copy_style(grid, c, 7, row);
        }
        for r in std::iter::once(row).chain(7..=20) {
            match month_label(r, true).as_deref().map(|t| (t, t.parse::<i64>())) {
                Some((_, Ok(n))) => self.put(grid, &format!("A{r}"), Some(n), None),
                Some((t, Err(_))) => set_text(grid, &format!("A{r}"), t),
                None => {}
            }
        }
    }

    /// 익월지급의 급여 열 합계: 12행 계(1~5월), 19행 계(6~11월), 21행 총계(12+19+20행, 4행 제외).
    /// 신고서(D)는 계 행과 12월 행에 지급액(C)−미제출비과세(L).
    fn deferred_sums(&mut self, grid: &mut Element, ledger: &Ledger, c: usize, total: usize) {
        let a = col(c);
        let parts = [(12usize, 1..=5usize, 7..=11usize), (19, 6..=11, 13..=18)];
        if c == 4 {
            for (end, months, _) in parts.clone() {
                let key = if end == 12 { "D13" } else { "D20" };
                if ledger.extra(key).is_none() {
                    let reported: i64 =
                        months.map(|m| ledger.v[m][3].unwrap_or(0) - ledger.v[m][12].unwrap_or(0)).sum();
                    self.put(grid, &format!("D{end}"), Some(reported), Some(&format!("C{end}-L{end}")));
                }
            }
            let december = ledger.v[12][3].unwrap_or(0) - ledger.v[12][12].unwrap_or(0);
            self.put(grid, "D20", Some(december), Some("C20-L20"));
            // 양식에서 반기 계였던 D13은 이제 6월 행이다.
            self.put(grid, "D13", None, None);
        } else {
            for (end, months, rows) in parts {
                let refs: Vec<String> = rows.map(|r| format!("{a}{r}")).collect();
                let args = format!("{}:{}", refs[0], refs[refs.len() - 1]);
                let required = if missing(c) { months.count() } else { 0 };
                self.sum(grid, &format!("{a}{end}"), &args, &refs, required);
            }
        }
        let ends = [format!("{a}12"), format!("{a}19"), format!("{a}20")];
        self.sum(grid, &format!("{a}{total}"), &ends.join(","), &ends, 3);
    }

    fn fill(&mut self, worksheet: &mut Element, ledger: &Ledger, layout: Layout) {
        let (grid_pos, mut grid) = take_child(worksheet, "sheetData");
        let r = |half_row: usize| layout.row(half_row);
        for m in 1..=12 {
            for c in 2..=24 {
                if c == 4 {
                    continue;
                }
                let row = layout.month_row_in(m, c);
                self.month_cell(&mut grid, ledger, layout, m, c, row);
            }
        }
        if layout.deferred {
            self.deferred_rows(&mut grid, ledger, layout);
        }
        // 귀속월 배치인 사업·기타소득: 4행에 전년도 이전 귀속분(계·총계에 넣지 않음)
        for c in 17..=24 {
            if layout.by_attribution(c) {
                self.month_cell(&mut grid, ledger, layout, 0, c, PRIOR_DECEMBER_ROW);
                copy_style(&mut grid, c, 7, PRIOR_DECEMBER_ROW);
            }
        }
        // 월별 신고는 월 열이 없어 A열이 4행의 이름을 맡는다(반기 신고는 월 열이나 익월지급 급여 열이 적는다).
        if !layout.semiannual && (layout.business || layout.other) {
            self.put(&mut grid, &format!("A{PRIOR_DECEMBER_ROW}"), Some(12), None);
            copy_style(&mut grid, 1, 7, PRIOR_DECEMBER_ROW);
        }
        for (key, value) in &ledger.extra {
            // 반기 신고서 금액(D13·D20)은 반기 신고에만 있다.
            let half_row: usize = key.trim_start_matches(|ch: char| ch.is_alphabetic()).parse().expect("셀 주소");
            if !layout.semiannual && (half_row == 13 || half_row == 20) {
                continue;
            }
            // 익월지급: 급여 반기 계는 12행(1~5월)·19행(6~11월)
            let half_row = match half_row {
                13 if layout.deferred => 12,
                20 if layout.deferred => 19,
                other => other,
            };
            let a = col(col_index(key) as usize);
            self.put(&mut grid, &format!("{a}{}", r(half_row)), *value, None);
        }
        for c in ["E", "F"] {
            self.sum(&mut grid, &format!("{c}3"), &format!("{c}1:{c}2"), &[format!("{c}1"), format!("{c}2")], 2);
        }
        let total = r(21);
        for c in 2..=24 {
            let a = col(c);
            if layout.semiannual && layout.by_attribution(c) {
                self.deferred_sums(&mut grid, ledger, c, total);
            } else if layout.semiannual {
                for end in [13usize, 20] {
                    if c == 4 {
                        if ledger.extra(&format!("{a}{end}")).is_none() {
                            let first = if end == 13 { 1 } else { 7 };
                            let reported: i64 = (first..first + 6)
                                .map(|m| ledger.v[m][3].unwrap_or(0) - ledger.v[m][12].unwrap_or(0))
                                .sum();
                            self.put(&mut grid, &format!("{a}{end}"), Some(reported), Some(&format!("C{end}-L{end}")));
                        }
                        continue;
                    }
                    let refs: Vec<String> = (end - 6..end).map(|i| format!("{a}{i}")).collect();
                    let args = format!("{}:{}", refs[0], refs[5]);
                    self.sum(&mut grid, &format!("{a}{end}"), &args, &refs, if missing(c) { 6 } else { 0 });
                }
                let halves = [format!("{a}13"), format!("{a}20")];
                self.sum(&mut grid, &format!("{a}{total}"), &halves.join(","), &halves, 2);
            } else {
                // 월별 신고: 신고서 금액은 매월 지급액에서 미제출비과세를 뺀 값이다.
                if c == 4 {
                    for m in 1..=12 {
                        let row = layout.month_row(m);
                        let reported = ledger.v[m][3].unwrap_or(0) - ledger.v[m][12].unwrap_or(0);
                        self.put(&mut grid, &format!("D{row}"), Some(reported), Some(&format!("C{row}-L{row}")));
                    }
                }
                let refs: Vec<String> = (1..=12).map(|m| format!("{a}{}", layout.month_row(m))).collect();
                let args = format!("{}:{}", refs[0], refs[11]);
                self.sum(&mut grid, &format!("{a}{total}"), &args, &refs, if missing(c) { 12 } else { 0 });
            }
        }
        if !ledger.employer.is_empty() {
            // 업체명: A열 너비를 이름에 맞춘다(아래 열 너비). 아주 길면 빈 B1로 넘쳐 보인다.
            let a1 = cell(&mut grid, "A1");
            *a1 = text_cell("A", 1, &ledger.employer);
        }
        let l_total = self.get(&format!("L{total}"));
        let (r23, r26, r27) = (r(23), r(26), r(27));
        self.put(&mut grid, &format!("D{r26}"), l_total, Some(&format!("L{total}")));
        self.put(&mut grid, &format!("H{r26}"), l_total, Some(&format!("L{total}")));
        for a in ["B", "C", "D", "E", "F", "G", "H", "I", "J"] {
            let refs: Vec<String> = (21..=26).map(|i| format!("{a}{}", r(i))).collect();
            let args = format!("{a}{total}:{a}{r26}");
            let sum_all: i64 = refs.iter().map(|x| self.get(x).unwrap_or(0)).sum();
            if a == "H" || a == "D" {
                let additions = if a == "H" { format!(",K{r23}") } else { String::new() };
                let ready =
                    self.get(&format!("{a}{total}")).is_some() && (a == "D" || self.get(&format!("H{r23}")).is_some());
                let test = if a == "H" { format!("COUNT(H{total},H{r23})=2") } else { format!("ISNUMBER(D{total})") };
                let f = format!("IF({test},SUM({args}{additions}),\"\")");
                self.put(&mut grid, &format!("{a}{r27}"), ready.then_some(sum_all), Some(&f));
            } else {
                let needed: Vec<String> = if a == "I" || a == "J" {
                    vec![format!("{a}{total}"), format!("{a}{r23}")]
                } else {
                    vec![format!("{a}{total}")]
                };
                let ready = needed.iter().all(|x| self.get(x).is_some());
                let f = format!("IF(COUNT({})={},SUM({args}),\"\")", needed.join(","), needed.len());
                self.put(&mut grid, &format!("{a}{r27}"), ready.then_some(sum_all), Some(&f));
            }
        }
        let last_row = self.exit_rows(&mut grid, ledger, layout);
        worksheet.children[grid_pos] = Node::Element(grid);
        if let Some(d) = worksheet.child_mut("dimension") {
            d.set_attr("ref", format!("A1:X{}", last_row.max(r27)));
        }

        let numbers = &self.numbers;
        let columns = worksheet.child_mut("cols").expect("cols");
        let original: Vec<Element> = columns.elements().cloned().collect();
        columns.remove_nodes();
        for c in 1..=24usize {
            let source = original.iter().find(|e| {
                let min: usize = e.attr("min").and_then(|v| v.parse().ok()).unwrap_or(0);
                let max: usize = e.attr("max").and_then(|v| v.parse().ok()).unwrap_or(0);
                min <= c && max >= c
            });
            let mut col_el = source.cloned().unwrap_or_else(|| Element::new("col"));
            let mut width: f64 = source.and_then(|s| s.attr("width")).and_then(|w| w.parse().ok()).unwrap_or(8.5);
            if c == 11 || c == 12 {
                width = width.max(17.0);
            }
            if c == 1 && !ledger.employer.is_empty() {
                width = width.max(text_width(&ledger.employer).min(EMPLOYER_MAX_WIDTH));
            }
            let unused_other = c >= 21 && !ledger.has_other && !(1..=12).any(|m| ledger.v[m][c].is_some());
            if ((13..=16).contains(&c) && !ledger.has_daily)
                || ((17..=20).contains(&c) && !ledger.has_business)
                || unused_other
            {
                col_el.set_attr("hidden", "1");
            }
            for (key, value) in numbers {
                if let Some(v) = value
                    && col_index(key) as usize == c
                {
                    width = width.max((num(*v).chars().count() + 4) as f64);
                }
            }
            col_el.set_attr("min", c);
            col_el.set_attr("max", c);
            col_el.set_attr("width", fmt_width(width));
            col_el.set_attr("customWidth", 1);
            columns.push(col_el);
        }
    }

    /// 표 아래 중도퇴사자 목록. 머리글(B열 "퇴직소득") 다음 줄부터 퇴사월(B, 그 달 첫 줄에만)·성명(C)과
    /// 퇴직금(E)·퇴직소득세(F)·퇴직지방소득세(G)를 적는다. 같은 달에 두 명 이상이면 월계,
    /// 반기 신고면 퇴사자가 있는 반기마다 계를 붙인다(C열에 이름표, D열에 인원).
    /// 마지막으로 쓴 행 번호를 돌려준다(목록이 없으면 0).
    fn exit_rows(&mut self, grid: &mut Element, ledger: &Ledger, layout: Layout) -> usize {
        if ledger.exits.is_empty() {
            return 0;
        }
        const AMOUNT_COLS: [&str; 3] = ["E", "F", "G"];
        // 금액 칸은 값이 없어도 표와 같은 회계 서식(양식의 4번 스타일: 쉼표, 0은 -)을 둔다.
        let amounts = |w: &mut Writer, grid: &mut Element, row: usize, values: [Option<(i64, Option<String>)>; 3]| {
            for (a, v) in AMOUNT_COLS.iter().zip(values) {
                let address = format!("{a}{row}");
                match v {
                    Some((val, formula)) => w.put(grid, &address, Some(val), formula.as_deref()),
                    None => {
                        cell(grid, &address);
                    }
                }
                cell(grid, &address).set_attr("s", AMOUNT_STYLE);
            }
        };
        let text = |grid: &mut Element, col: &str, row: usize, value: &str| {
            *cell(grid, &format!("{col}{row}")) = text_cell(col, row, value);
        };
        let person = |w: &mut Writer, grid: &mut Element, row: usize, month: Option<u32>, first: bool, x: &Exit| {
            if first {
                match month {
                    Some(m) => w.put(grid, &format!("B{row}"), Some(i64::from(m)), None),
                    None => text(grid, "B", row, "?"),
                }
            }
            text(grid, "C", row, &x.name);
            amounts(w, grid, row, x.retirement.map_or([None, None, None], |v| v.map(|n| Some((n, None)))));
        };
        let subtotal = |w: &mut Writer, grid: &mut Element, row: usize, label: &str, people: &[usize]| {
            text(grid, "C", row, label);
            w.put(grid, &format!("D{row}"), Some(people.len() as i64), None);
            let sums = AMOUNT_COLS.map(|a| {
                let refs: Vec<String> = people.iter().map(|r| format!("{a}{r}")).collect();
                refs.iter().any(|x| w.get(x).is_some()).then(|| {
                    let val = refs.iter().map(|x| w.get(x).unwrap_or(0)).sum();
                    (val, Some(format!("SUM({})", refs.join(","))))
                })
            });
            amounts(w, grid, row, sums);
        };

        let header = layout.row(27) + EXITS_GAP;
        text(grid, "B", header, "퇴직소득");
        let mut row = header + 1;
        let halves: &[(u32, u32)] = if layout.semiannual { &[(1, 6), (7, 12)] } else { &[(1, 12)] };
        for &(first, last) in halves {
            let mut half_people = Vec::new();
            for m in first..=last {
                let mut month_people = Vec::new();
                for (i, x) in ledger.exits.iter().filter(|x| x.month == Some(m)).enumerate() {
                    person(self, grid, row, Some(m), i == 0, x);
                    month_people.push(row);
                    row += 1;
                }
                if month_people.len() >= 2 {
                    subtotal(self, grid, row, "월계", &month_people);
                    row += 1;
                }
                half_people.extend(month_people);
            }
            if layout.semiannual && !half_people.is_empty() {
                subtotal(self, grid, row, "계", &half_people);
                row += 1;
            }
        }
        for (i, x) in ledger.exits.iter().filter(|x| x.month.is_none()).enumerate() {
            person(self, grid, row, None, i == 0, x);
            row += 1;
        }
        row - 1
    }
}

/// 업체명에 맞춰 넓히는 A열의 최대 너비. A열은 두 쪽 인쇄 때 쪽마다 되풀이된다.
const EMPLOYER_MAX_WIDTH: f64 = 24.0;

/// 맑은 고딕 11pt에서 글자가 차지하는 열 너비(한글 등 전각 2, 나머지 1)와 여백.
fn text_width(text: &str) -> f64 {
    let chars: usize = text.chars().map(|ch| if ch as u32 >= 0x1100 { 2 } else { 1 }).sum();
    chars as f64 + 0.75
}

/// 급여 열(A~L) 다음, 일용직·사업소득·기타소득 열(M~X)이 시작하는 열 번호
const OTHER_INCOME_FIRST_COL: usize = 13;

/// 열 너비(글자 수)를 포인트로. 맑은 고딕 11pt의 숫자 폭은 8픽셀 안팎이지만 PC·글꼴에 따라
/// 넓어질 수 있어, 9픽셀로 넉넉히 잡는다(픽셀 = 너비×9+5, 1픽셀 = 0.75pt).
fn col_points(width: f64) -> f64 {
    (width * 9.0 + 5.0).trunc() * 0.75
}

/// 인쇄 설정. A4 가로로,
/// - 급여 열만 보이면 한 페이지에 맞춘다.
/// - 일용직·사업소득·기타소득 열이 보이면 급여(A~L)와 그 밖(M~X) 두 페이지로 나누고,
///   두 페이지 모두 왼쪽에 월(A열)을 반복한다. 엑셀은 '한 페이지에 맞춤'에서 직접 넣은
///   페이지 나누기를 무시하므로, 열 너비로 계산한 고정 배율을 쓴다.
///
/// 두 페이지로 나눴으면 통합 문서에 넣을 인쇄 제목(A열 반복) 정의를 돌려준다.
/// `repeat_first`면 두 번째 쪽에도 A열(월)을 되풀이한다(두 번째 쪽 첫 묶음 앞에 월 열을 넣었으면 되풀이하지 않는다).
fn print_setup(ws: &mut Element, sheet_index: usize, sheet_name: &str, repeat_first: bool) -> Option<Element> {
    let widths: Vec<(usize, f64)> = ws
        .child("cols")
        .map(|cols| {
            cols.elements()
                .filter(|c| c.attr("hidden") != Some("1"))
                .filter_map(|c| {
                    let min: usize = c.attr("min")?.parse().ok()?;
                    let w: f64 = c.attr("width")?.parse().ok()?;
                    Some((min, w))
                })
                .collect()
        })
        .unwrap_or_default();
    let two_pages = widths.iter().any(|&(c, _)| c >= OTHER_INCOME_FIRST_COL);

    let setup = ws.child_mut("pageSetup").expect("양식에 인쇄 설정이 없습니다");
    setup.set_attr("paperSize", 9);
    setup.set_attr("orientation", "landscape");
    if !two_pages {
        setup.set_attr("fitToWidth", 1);
        setup.set_attr("fitToHeight", 1);
        if ws.child("sheetPr").is_none() {
            let p = ws.position("dimension").unwrap_or(0);
            ws.children.insert(p, Node::Element(Element::new("sheetPr")));
        }
        let pr = ws.child_mut("sheetPr").expect("sheetPr");
        if pr.child("pageSetUpPr").is_none() {
            pr.push(Element::new("pageSetUpPr"));
        }
        pr.child_mut("pageSetUpPr").expect("pageSetUpPr").set_attr("fitToPage", 1);
        return None;
    }

    // 페이지마다 들어갈 너비: 1쪽은 A~L, 2쪽은 반복하는 A열 + M~X
    let first_col =
        if repeat_first { widths.iter().find(|&&(c, _)| c == 1).map_or(0.0, |&(_, w)| col_points(w)) } else { 0.0 };
    let page1: f64 = widths.iter().filter(|&&(c, _)| c < OTHER_INCOME_FIRST_COL).map(|&(_, w)| col_points(w)).sum();
    let page2: f64 = first_col
        + widths.iter().filter(|&&(c, _)| c >= OTHER_INCOME_FIRST_COL).map(|&(_, w)| col_points(w)).sum::<f64>();
    let default_height: f64 =
        ws.child("sheetFormatPr").and_then(|f| f.attr("defaultRowHeight")).and_then(|h| h.parse().ok()).unwrap_or(16.5);
    let height: f64 = ws
        .child("sheetData")
        .map(|d| {
            let rows: Vec<&Element> = d.children_named("row").collect();
            let last = rows.iter().map(|r| row_no(r)).max().unwrap_or(0);
            (1..=last)
                .map(|n| {
                    rows.iter()
                        .find(|r| row_no(r) == n)
                        .and_then(|r| r.attr("ht"))
                        .and_then(|h| h.parse().ok())
                        .unwrap_or(default_height)
                })
                .sum()
        })
        .unwrap_or(0.0);
    let margin = |name: &str, default: f64| {
        ws.child("pageMargins").and_then(|m| m.attr(name)).and_then(|v| v.parse::<f64>().ok()).unwrap_or(default)
    };
    // A4 가로 841.9pt × 595.3pt에서 여백(인치)을 뺀 인쇄 영역
    let page_width = 841.9 - (margin("left", 0.7) + margin("right", 0.7)) * 72.0;
    let page_height = 595.3 - (margin("top", 0.75) + margin("bottom", 0.75)) * 72.0;
    let fit = (page_width / page1.max(page2)).min(page_height / height.max(1.0));
    // 글꼴 렌더링 차이를 생각해 1%를 덜 잡는다.
    let scale = ((fit * 100.0).floor() as i64 - 1).clamp(10, 100);

    let setup = ws.child_mut("pageSetup").expect("pageSetup");
    setup.remove_attr("fitToWidth");
    setup.remove_attr("fitToHeight");
    setup.set_attr("scale", scale);
    let breaks = Element::new("colBreaks").with_attr("count", 1).with_attr("manualBreakCount", 1).with_child(
        Element::new("brk").with_attr("id", OTHER_INCOME_FIRST_COL - 1).with_attr("max", 1048575).with_attr("man", 1),
    );
    // 배율을 넉넉히 잡아 남는 폭은 가운데 맞춤으로 양쪽에 나눈다.
    if ws.child("printOptions").is_none() {
        let p = ws.position("pageMargins").expect("양식에 여백 설정이 없습니다");
        ws.children.insert(p, Node::Element(Element::new("printOptions")));
    }
    ws.child_mut("printOptions").expect("printOptions").set_attr("horizontalCentered", 1);
    let after = ws.position("headerFooter").or_else(|| ws.position("pageSetup")).expect("pageSetup");
    ws.children.insert(after + 1, Node::Element(breaks));
    repeat_first.then(|| {
        Element::new("definedName")
            .with_attr("name", "_xlnm.Print_Titles")
            .with_attr("localSheetId", sheet_index)
            .with_text(&format!("'{sheet_name}'!$A:$A"))
    })
}

static RE_CELL_REF: LazyLock<Regex> = LazyLock::new(|| Regex::new(r"\b(\$?)([A-Z]{1,3})(\$?)(\d+)\b").unwrap());

/// 주소의 열이 `from` 이상이면 한 칸 오른쪽으로
fn shift_ref(address: &str, from: u32) -> String {
    RE_CELL_REF
        .replace_all(address, |c: &regex::Captures| {
            let idx = col_index(&c[2]);
            let name = if idx >= from { col_name(idx + 1) } else { c[2].to_string() };
            format!("{}{name}{}{}", &c[1], &c[3], &c[4])
        })
        .into_owned()
}

/// `from`열 앞에 월 열을 넣는다. `from`열부터 오른쪽(값·수식·병합·열 너비)은 한 칸씩 밀린다.
/// 그 묶음의 행의 월이 왼쪽(급여 A열 또는 앞 묶음)과 다를 때 쓴다. `attribution`이면 귀속월 배치의 이름
/// (4행 12, 1~5, 계, 6~11, 계, 12, 총계), 아니면 지급월 1~6, 계, 7~12, 계, 총계다.
fn insert_month_column(ws: &mut Element, from: usize, attribution: bool) {
    let from = from as u32;
    let mut labels: HashMap<usize, Option<String>> = HashMap::new();
    let grid = ws.child_mut("sheetData").expect("sheetData");
    for row in grid.elements_mut().filter(|e| e.local() == "row") {
        row.remove_attr("spans");
        for c in row.elements_mut().filter(|e| e.local() == "c") {
            let address = c.attr("r").unwrap_or("").to_string();
            if col_index(&address) >= from {
                c.set_attr("r", shift_ref(&address, from));
            }
            if let Some(f) = c.child_mut("f") {
                let shifted = shift_ref(&f.text(), from);
                f.remove_nodes();
                f.children.push(Node::Text(shifted));
                if let Some(r) = f.attr("ref").map(|r| shift_ref(r, from)) {
                    f.set_attr("ref", r);
                }
            }
        }
    }
    // 월 열: 양식 A열(반기별)과 같은 서식. 4행은 양식에 서식이 없어 7행(1월)을 따른다.
    let first_row = if attribution { PRIOR_DECEMBER_ROW } else { 5 };
    for r in first_row..=21usize {
        let source = if r == PRIOR_DECEMBER_ROW { 7 } else { r };
        let style = cell(grid, &format!("A{source}")).attr("s").map(String::from);
        labels.insert(r, style);
    }
    let name = col_name(from);
    for r in first_row..=21usize {
        let address = format!("{name}{r}");
        let label = month_label(r, attribution);
        let c = cell(grid, &address);
        if let Some(Some(style)) = labels.get(&r) {
            c.set_attr("s", style);
        }
        match label {
            Some(text) if text.parse::<i64>().is_ok() => {
                c.remove_attr("t");
                c.push(Element::new("v").with_text(&text));
            }
            Some(text) => set_text(grid, &address, &text),
            None => {}
        }
    }
    if let Some(merges) = ws.child_mut("mergeCells") {
        for m in merges.elements_mut() {
            if let Some(r) = m.attr("ref").map(|r| shift_ref(r, from)) {
                m.set_attr("ref", r);
            }
        }
        merges.push(Element::new("mergeCell").with_attr("ref", format!("{name}5:{name}6")));
        let count = merges.elements().count();
        merges.set_attr("count", count);
    }
    if let Some(cols) = ws.child_mut("cols") {
        let mut first = None;
        for c in cols.elements_mut() {
            let min: u32 = c.attr("min").and_then(|v| v.parse().ok()).unwrap_or(0);
            if min == 1 {
                first = Some(c.clone());
            }
            if min >= from {
                c.set_attr("min", min + 1);
                let max: u32 = c.attr("max").and_then(|v| v.parse().ok()).unwrap_or(min);
                c.set_attr("max", max + 1);
            }
        }
        let mut month = first.unwrap_or_else(|| Element::new("col").with_attr("width", 9));
        month.set_attr("min", from);
        month.set_attr("max", from);
        month.set_attr("width", 6);
        month.set_attr("customWidth", 1);
        month.remove_attr("hidden");
        let pos = cols
            .children
            .iter()
            .position(
                |n| matches!(n, Node::Element(e) if e.attr("min").and_then(|v| v.parse::<u32>().ok()) > Some(from)),
            )
            .unwrap_or(cols.children.len());
        cols.children.insert(pos, Node::Element(month));
    }
    if let Some(d) = ws.child_mut("dimension")
        && let Some(r) = d.attr("ref").map(|r| shift_ref(r, from))
    {
        d.set_attr("ref", r);
    }
}

/// 4행처럼 양식에 서식이 없는 칸은 같은 열의 다른 행(7행, 1월) 서식을 따른다.
fn copy_style(grid: &mut Element, c: usize, from_row: usize, to_row: usize) {
    let style = cell(grid, &format!("{}{from_row}", col(c))).attr("s").map(String::from);
    if let Some(style) = style {
        cell(grid, &format!("{}{to_row}", col(c))).set_attr("s", style);
    }
}

/// 월 열(A열 또는 넣은 월 열)의 행 이름(반기 신고). 5행 "월", 21행 "총계".
/// 귀속월 배치: 4행 12(전년도), 7~11행 1~5, 12행 계, 13~18행 6~11, 19행 계, 20행 12.
/// 지급월 배치(양식): 7~12행 1~6, 13행 계, 14~19행 7~12, 20행 계.
fn month_label(row: usize, attribution: bool) -> Option<String> {
    let label = match (row, attribution) {
        (5, _) => "월".to_string(),
        (21, _) => "총계".to_string(),
        (PRIOR_DECEMBER_ROW | 20, true) => "12".to_string(),
        (12 | 19, true) | (13 | 20, false) => "계".to_string(),
        (7..=11, true) | (7..=12, false) => (row - 6).to_string(),
        (13..=18, true) | (14..=19, false) => (row - 7).to_string(),
        _ => return None,
    };
    Some(label)
}

/// 셀에 글자를 넣는다(서식은 그대로).
fn set_text(grid: &mut Element, address: &str, text: &str) {
    let c = cell(grid, address);
    c.remove_nodes();
    c.set_attr("t", "inlineStr");
    c.push(Element::new("is").with_child(Element::new("t").with_text(text)));
}

fn text_cell(c: &str, row: usize, text: &str) -> Element {
    Element::new("c")
        .with_attr("r", format!("{c}{row}"))
        .with_attr("t", "inlineStr")
        .with_child(Element::new("is").with_child(Element::new("t").with_text(text)))
}

/// 결과 시트 이름: 반기 신고면 반기별, 월별 신고면 월별
pub fn sheet_name(ledger: &Ledger) -> &'static str {
    if ledger.semiannual { "반기별" } else { "월별" }
}

/// 작성 안내 시트의 줄들
pub fn guide_lines(ledger: &Ledger) -> Vec<(String, String)> {
    let mut lines: Vec<(String, String)> = Vec::new();
    let mut line = |k: &str, v: String| lines.push((k.to_string(), v));
    let count = |has: bool, n: i64| if has { format!("{n}건") } else { "미입력".to_string() };
    let layout = Layout::of(ledger);
    let sheet = sheet_name(ledger);
    line("집계 기준", format!("{sheet} 시트의 월별 내역과 합계는 선택한 원천 자료로 작성했습니다."));
    if layout.deferred {
        line(
            "지급 시기",
            "익월지급(귀속월 다음 달에 급여 지급). 급여(A~L열)는 귀속월 기준입니다: 4행 전년도 12월, 7~11행 1~5월, 12행 계(1~5월), 13~18행 6~11월, 19행 계(6~11월), 20행 12월, 21행 총계(1~12월). 4행은 계·총계에 넣지 않습니다. 상반기 원천징수이행상황신고(지급 1~6월)는 4행과 12행, 하반기(지급 7~12월)는 19행을 더해 봅니다. 연말정산은 21행(귀속 1~12월)입니다.".into(),
        );
    }
    let month_columns = layout.month_columns(ledger);
    for (g, &first) in GROUP_FIRST_COLS.iter().enumerate().skip(1) {
        let Some(a) = ledger.attributed[g - 1].as_ref().filter(|_| layout.by_attribution(first)) else {
            continue;
        };
        let name = GROUP_NAMES[g];
        let cols = format!("{}~{}", final_col(first, &month_columns), final_col(first + 3, &month_columns));
        let rows = if layout.semiannual {
            "4행 전년도 귀속분, 7~11행 1~5월, 12행 계(1~5월), 13~18행 6~11월, 19행 계(6~11월), 20행 12월, 21행 총계(귀속 1~12월). 4행은 계·총계에 넣지 않으며 인원은 귀속월별로 셉니다. 원천징수이행상황신고(지급 기준)는 상반기 4행과 12행, 하반기 19행을 더해 봅니다."
        } else {
            "4행 전년도 귀속분, 7~18행 1~12월, 19행 총계(귀속 1~12월). 4행은 총계에 넣지 않으며 인원은 귀속월별로 셉니다. 원천징수이행상황신고서(지급월 기준)에 옮길 값이 표와 다른 달은 확인 사항에 적었습니다."
        };
        let december = layout.month_row_in(12, first);
        let next_january = a.moved.iter().filter(|x| x.paid.year() > ledger.year).count();
        line(
            &format!("{name} 귀속월"),
            format!(
                "귀속년월과 지급월이 다른 건이 {}건 있어 {name}({cols}열)은 귀속월 기준입니다: {rows} {}",
                a.moved.len(),
                if next_january > 0 {
                    format!("다음 해 1월 지급분 {next_january}건은 귀속월 행(12월 귀속이면 {december}행)에 넣었습니다.")
                } else {
                    format!(
                        "자료에 다음 해 1월 지급분이 없습니다. 12월 귀속분을 다음 해 1월에 지급했다면 1월~다음 해 1월 지급분으로 내려받아야 {december}행(12월)에 들어갑니다."
                    )
                }
            ),
        );
        if layout.semiannual {
            for x in &a.crossing {
                line(
                    CHECK_KEY,
                    format!(
                        "{name} {}-{:02} 귀속·{} 지급({}원)은 지급 반기와 놓인 행(귀속월)의 반기가 다릅니다. 반기 신고서와 대조할 때 옮겨서 보세요.",
                        x.year,
                        x.month,
                        x.paid,
                        num(x.amount)
                    ),
                );
            }
            continue;
        }
        // 월별 신고: 표의 그 달(귀속월)과 지급월 값이 다른 달은 신고서에 옮길 지급월 값을 적는다.
        for m in 1..=12 {
            let paid: Vec<i64> = (first..first + 4).map(|c| ledger.v[m][c].unwrap_or(0)).collect();
            if paid.iter().zip(&a.v[m]).all(|(p, x)| *p == x.unwrap_or(0)) {
                continue;
            }
            line(
                CHECK_KEY,
                format!(
                    "{m}월 원천징수이행상황신고서(지급월 기준)는 {name} {}명, 지급액 {}원, 소득세 {}원, 지방소득세 {}원입니다. 표의 {}행은 귀속 {m}월분입니다.",
                    paid[0],
                    num(paid[1]),
                    num(paid[2]),
                    num(paid[3]),
                    layout.month_row(m)
                ),
            );
        }
    }
    if !month_columns.is_empty() {
        let parts: Vec<String> = month_columns
            .iter()
            .map(|&(first, attribution)| {
                let groups: Vec<&str> = GROUP_FIRST_COLS
                    .iter()
                    .enumerate()
                    .filter(|&(g, &f)| {
                        let next = month_columns.iter().map(|&(x, _)| x).find(|&x| x > first).unwrap_or(usize::MAX);
                        f >= first && f < next && group_visible(ledger, g)
                    })
                    .map(|(g, _)| GROUP_NAMES[g])
                    .collect();
                let kind = if attribution {
                    "귀속월: 4행 전년도, 1~5, 계, 6~11, 계, 12, 총계"
                } else {
                    "지급월: 1~6, 계, 7~12, 계, 총계"
                };
                let label = col(first + month_columns.iter().filter(|&&(x, _)| x < first).count());
                format!("{label}열은 {}({kind})", groups.join("·"))
            })
            .collect();
        line("월 열", format!("행의 월이 왼쪽과 다른 묶음 앞에 월 열을 넣었습니다. {}의 월입니다.", parts.join(", ")));
    }
    line(
        "입력 내역",
        format!(
            "{}년 월별 급여대장 12개{} · 일용직 {} · 사업소득 {} · 기타소득 {}",
            ledger.year,
            if layout.deferred && ledger.has_prior_december() {
                format!(" + {}년 12월", ledger.year - 1)
            } else {
                String::new()
            },
            count(ledger.has_daily, ledger.day_records),
            count(ledger.has_business, ledger.biz_records),
            count(ledger.has_other, ledger.other_records)
        ),
    );
    line("급여 인원", "지급액계가 양수인 사원코드를 월별로 셉니다. 지급액이 0원인 무급 육아휴직자는 제외하며 공제 내역은 그대로 반영합니다.".into());
    line("중도퇴사 추정", "12월 전 마지막 등재 이후 연말까지 다시 나타나지 않은 사원을 포함합니다. 12월은 일반 세목에 음수 환급이 있는 경우만 포함합니다.".into());
    line("인원과 급여", "퇴사 추정월에 사원의 해당 연도 누적 지급액을 집계합니다. 휴직·재입사나 12월 퇴사는 급여대장만으로 확정하기 어렵습니다.".into());
    line("급여 세액", "퇴사 추정월에 발생한 일반 소득세·지방소득세의 음수분을 I·J열에 배분합니다. E·F열과 더하면 급여대장 월별 세목 합계와 같습니다.".into());
    line("연말정산", "급여대장의 별도 연말정산 세액은 E1:F2에 양수·음수로 나누며 E3:F3에 합산합니다.".into());
    line(
        "일용직·사업소득",
        "지급월별로 소득자를 한 번씩 셉니다. 일용직은 과세 지급액, 사업소득은 원천의 지급액을 사용합니다.".into(),
    );
    let other: Vec<String> = (21..=24).map(|c| final_col(c, &month_columns)).collect();
    line(
        "기타소득",
        format!(
            "{}열 인원은 같은 달 중복을 제거합니다. {}열은 필요경비 차감 전 지급금액, {}·{}열은 소득/법인세와 지방소득세입니다.",
            other[0], other[1], other[2], other[3]
        ),
    );
    line(
        "제출·미제출 비과세",
        "K열은 식대, L열은 자가운전 또는 자가운전보조비입니다. 월 지급액계에 이미 포함된 수당을 항목별로 집계합니다."
            .into(),
    );
    if layout.deferred {
        line("신고서 계산액", "12행 계(1~5월)·19행 계(6~11월)·20행 12월에 지급액(C)에서 미제출비과세(L)를 뺀 값을 D열에 표시합니다. 상반기 신고서와 대조할 때는 4행(전년도 12월)을 직접 더하세요. 12월(귀속)분은 다음 해 상반기에 신고하지만 연간 대조(27행)를 위해 D20에 넣었습니다.".into());
    } else if layout.semiannual {
        line("신고서 계산액", "상·하반기 소계에서 지급액(C)에서 미제출비과세(L)를 뺀 값을 D13·D20에 표시합니다. 월별 행의 D열은 비워 둡니다. 반기 금액을 직접 보완했다면 그 값을 우선합니다.".into());
    } else {
        line("신고서 계산액", "월마다 지급액(C)에서 미제출비과세(L)를 뺀 값을 D열에 표시합니다.".into());
    }
    line(
        "중도퇴사 금액",
        "H열은 해당 사원의 누적 지급액에서 같은 기간 자가운전보조비를 뺀 금액입니다. 식대는 포함합니다.".into(),
    );
    let (r22, r23, r26, r27) = (layout.row(22), layout.row(23), layout.row(26), layout.row(27));
    line(
        "연말 대조",
        format!(
            "H{r22}(계속제비)의 기본값은 연말 계속근무자로 분류된 사원의 연간 식대입니다. H{r23}은 같은 사원의 누적 지급액에서 식대와 자가운전을 뺀 연말 급여입니다."
        ),
    );
    line(
        "최종 대조",
        format!(
            "{r26}행(미비)에 연간 미제출비과세를 한 번 가산합니다. {r27}행은 급여대장(C), 신고 계산액 대조(D), 퇴사·연말 급여 대조(H)의 최종 합계입니다."
        ),
    );
    line(
        "연인원",
        "반기·연간 인원은 월별 인원의 합입니다. 같은 소득자가 여러 달에 걸쳐 지급받으면 각 지급월에 포함됩니다.".into(),
    );
    for note in &ledger.notes {
        line(CHECK_KEY, note.clone());
    }
    // 전년도 12월 줄(4행)은 익월지급 결과에만 있다.
    let prior_leavers = ledger.v[0][7].unwrap_or(0);
    if layout.deferred && prior_leavers > 0 {
        line(
            CHECK_KEY,
            format!(
                "전년도 12월 급여대장에서 올해 대장에 다시 나오지 않고 환급이 있는 {prior_leavers}명을 4행 중도퇴사(G·I·J열)로 보았습니다. 누적 지급액(H4)은 전년도 자료가 없어 비워 두었습니다."
            ),
        );
    }
    if !ledger.exits.is_empty() {
        let totals = if layout.semiannual {
            "같은 달 퇴사자가 둘 이상이면 월계, 퇴사자가 있는 반기마다 계를 붙이고 D열에 인원을 적습니다."
        } else {
            "같은 달 퇴사자가 둘 이상이면 월계를 붙이고 D열에 인원을 적습니다."
        };
        let retirement = if ledger.exits.iter().any(|x| x.retirement.is_some()) {
            "퇴직소득 자료의 퇴직금·퇴직소득세·퇴직지방소득세를 E·F·G열에 적었습니다."
        } else {
            "퇴직금·퇴직소득세·퇴직지방소득세(E·F·G열)는 퇴직소득 자료를 넣으면 채웁니다."
        };
        let header = r27 + EXITS_GAP;
        line(
            "중도퇴사자",
            format!(
                "중도퇴사자 목록 {}명을 사원코드로 급여대장과 맞춰 {sheet} 시트 {header}행(B열 \"퇴직소득\") 아래 {}행부터 퇴사월(B열)과 성명(C열)으로 적었습니다. 퇴사월은 급여대장의 마지막 등재월(중도퇴사 정산월)이고 그 달 첫 줄에만 적습니다. {totals} {retirement}",
                ledger.exits.len(),
                header + 1
            ),
        );
    }
    // 원본에 없는 줄: 급여대장 실물과 대조할 사원(맨 끝에 붙여 원본 줄의 위치는 그대로 둔다)
    for note in ledger.review_notes([r22, r23]) {
        line(REVIEW_KEY, note);
    }
    lines
}

fn guide_sheet(ledger: &Ledger) -> Element {
    let mut rows = Element::new("sheetData");
    for (i, (k, v)) in guide_lines(ledger).iter().enumerate() {
        let i = i + 1;
        rows.push(
            Element::new("row")
                .with_attr("r", i)
                .with_attr("ht", 24)
                .with_attr("customHeight", 1)
                .with_child(text_cell("A", i, k))
                .with_child(text_cell("B", i, v)),
        );
    }
    let cols = Element::new("cols")
        .with_child(
            Element::new("col")
                .with_attr("min", 1)
                .with_attr("max", 1)
                .with_attr("width", 23)
                .with_attr("customWidth", 1),
        )
        .with_child(
            Element::new("col")
                .with_attr("min", 2)
                .with_attr("max", 2)
                .with_attr("width", 125)
                .with_attr("customWidth", 1),
        );
    Element::new("worksheet").with_attr("xmlns", MAIN_NS).with_child(cols).with_child(rows)
}

/// 문서 속성의 시트 목록(결과 시트, 작성 안내)
fn app_properties(sheet: &str) -> Vec<u8> {
    format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n\
         <Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/extended-properties\" \
         xmlns:vt=\"http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes\">\
         <Application>Microsoft Excel</Application><DocSecurity>0</DocSecurity><ScaleCrop>false</ScaleCrop>\
         <HeadingPairs><vt:vector size=\"2\" baseType=\"variant\"><vt:variant><vt:lpstr>워크시트</vt:lpstr></vt:variant>\
         <vt:variant><vt:i4>2</vt:i4></vt:variant></vt:vector></HeadingPairs>\
         <TitlesOfParts><vt:vector size=\"2\" baseType=\"lpstr\"><vt:lpstr>{sheet}</vt:lpstr><vt:lpstr>작성 안내</vt:lpstr></vt:vector></TitlesOfParts>\
         <LinksUpToDate>false</LinksUpToDate><SharedDoc>false</SharedDoc><HyperlinksChanged>false</HyperlinksChanged>\
         <AppVersion>16.0300</AppVersion></Properties>"
    )
    .into_bytes()
}

/// 결과 통합 문서(xlsx)를 만든다.
pub fn workbook_bytes(ledger: &Ledger) -> Result<Vec<u8>, String> {
    if ledger.deferred {
        if !ledger.semiannual {
            return Err("익월지급은 반기 신고에서만 집계합니다.".into());
        }
        if !ledger.has_prior_december() {
            return Err(prior_december_missing(ledger));
        }
    }
    let mut template = zip::ZipArchive::new(std::io::Cursor::new(TEMPLATE)).map_err(|e| e.to_string())?;
    let mut parts: Vec<(String, Vec<u8>)> = Vec::new();
    for i in 0..template.len() {
        let mut f = template.by_index(i).map_err(|e| e.to_string())?;
        let mut bytes = Vec::new();
        f.read_to_end(&mut bytes).map_err(|e| e.to_string())?;
        let name = f.name().map_err(|e| e.to_string())?.to_string();
        parts.push((name, bytes));
    }
    let part = |name: &str| -> Result<Element, String> {
        let bytes = &parts.iter().find(|(n, _)| n == name).ok_or_else(|| format!("양식에 {name}이 없습니다."))?.1;
        xml::parse(bytes)
    };

    // 결과 시트는 신고 주기에 맞는 한 장(반기별 또는 월별)이다. 양식의 두 번째 시트(sheet2)는 쓰지 않는다.
    let layout = Layout::of(ledger);
    let name = sheet_name(ledger);
    let mut sheet = part("xl/worksheets/sheet1.xml")?;
    layout.shape(&mut sheet);
    Writer::default().fill(&mut sheet, ledger, layout);
    let month_columns = layout.month_columns(ledger);
    for &(first, attribution) in month_columns.iter().rev() {
        insert_month_column(&mut sheet, first, attribution);
    }
    // 두 번째 쪽 첫 묶음 앞에 월 열을 넣었으면 A열(월)을 되풀이하지 않는다.
    let first_group = (0..3).find(|&g| group_visible(ledger, g)).map(|g| GROUP_FIRST_COLS[g]);
    let repeat_first = !month_columns.iter().any(|&(f, _)| Some(f) == first_group);
    let mut wb = part("xl/workbook.xml")?;
    let sheets = wb.child_mut("sheets").ok_or("양식 통합 문서에 시트 목록이 없습니다.")?;
    let mut first = true;
    sheets.children.retain(|n| match n {
        Node::Element(e) if e.local() == "sheet" => std::mem::replace(&mut first, false),
        _ => true,
    });
    sheets.child_mut("sheet").expect("시트").set_attr("name", name);
    if let Some(titles) = print_setup(&mut sheet, 0, name, repeat_first) {
        let p = wb.position("sheets").ok_or("양식 통합 문서에 시트 목록이 없습니다.")? + 1;
        wb.children.insert(p, Node::Element(Element::new("definedNames").with_child(titles)));
    }

    let r_prefix = wb
        .attrs
        .iter()
        .find(|(k, v)| k.starts_with("xmlns:") && v == REL_NS)
        .map(|(k, _)| k.trim_start_matches("xmlns:").to_string())
        .unwrap_or_else(|| "r".into());
    wb.child_mut("sheets").ok_or("양식 통합 문서에 시트 목록이 없습니다.")?.push(
        Element::new("sheet")
            .with_attr("name", "작성 안내")
            .with_attr("sheetId", 90)
            .with_attr(&format!("{r_prefix}:id"), "rGuide"),
    );
    if let Some(calc) = wb.child_mut("calcPr") {
        calc.set_attr("calcMode", "auto");
        calc.set_attr("fullCalcOnLoad", "1");
    }
    let mut rels = part("xl/_rels/workbook.xml.rels")?;
    rels.children.retain(|n| !matches!(n, Node::Element(e) if e.attr("Target") == Some("worksheets/sheet2.xml")));
    rels.push(
        Element::new("Relationship")
            .with_attr("Id", "rGuide")
            .with_attr("Type", format!("{REL_NS}/worksheet"))
            .with_attr("Target", "worksheets/guide.xml"),
    );
    let mut ct = part("[Content_Types].xml")?;
    ct.children.retain(|n| !matches!(n, Node::Element(e) if e.attr("PartName") == Some("/xl/worksheets/sheet2.xml")));
    ct.push(
        Element::new("Override")
            .with_attr("PartName", "/xl/worksheets/guide.xml")
            .with_attr("ContentType", WORKSHEET_TYPE),
    );

    let mut styles = part("xl/styles.xml")?;
    dash_zero_counts(&mut styles)?;

    let replaced: Vec<(&str, Vec<u8>)> = vec![
        ("xl/worksheets/sheet1.xml", xml::write(&sheet)),
        ("xl/styles.xml", xml::write(&styles)),
        ("docProps/app.xml", app_properties(name)),
        ("xl/workbook.xml", xml::write(&wb)),
        ("xl/_rels/workbook.xml.rels", xml::write(&rels)),
        ("[Content_Types].xml", xml::write(&ct)),
        ("xl/worksheets/guide.xml", xml::write(&guide_sheet(ledger))),
    ];
    let mut out = zip::ZipWriter::new(std::io::Cursor::new(Vec::new()));
    let opts = zip::write::SimpleFileOptions::default().compression_method(zip::CompressionMethod::Deflated);
    for (name, bytes) in &parts {
        if name == "xl/worksheets/sheet2.xml" || replaced.iter().any(|(n, _)| n == name) {
            continue;
        }
        out.start_file(name.as_str(), opts).map_err(|e| e.to_string())?;
        out.write_all(bytes).map_err(|e| e.to_string())?;
    }
    for (name, bytes) in &replaced {
        out.start_file(*name, opts).map_err(|e| e.to_string())?;
        out.write_all(bytes).map_err(|e| e.to_string())?;
    }
    Ok(out.finish().map_err(|e| e.to_string())?.into_inner())
}

/// 인원수 칸도 금액 칸처럼 0을 -로 보이게 한다(양식은 일반 서식이라 0이 그대로 보였다).
/// 칸을 비우면 반기·총계 수식(COUNT로 여섯 달이 다 있는지 확인)이 빈칸이 되고, 빈칸은 아직 안
/// 채운 칸과 구별되지 않으므로 값은 0으로 두고 서식만 바꾼다.
fn dash_zero_counts(styles: &mut Element) -> Result<(), String> {
    let xf = styles
        .child_mut("cellXfs")
        .and_then(|x| x.elements_mut().nth(COUNT_STYLE))
        .ok_or("양식 서식에 인원수 스타일이 없습니다.")?;
    xf.set_attr("numFmtId", ACCOUNTING_FORMAT);
    xf.set_attr("applyNumberFormat", 1);
    Ok(())
}

/// 익월지급인데 전년도 12월 급여대장이 없을 때의 안내
pub fn prior_december_missing(ledger: &Ledger) -> String {
    format!(
        "익월지급은 맨 위에 전년도 12월(귀속) 줄이 필요합니다. 전년도 12월 급여대장({}-{}12.xlsx)을 함께 넣으세요.",
        ledger.employer,
        ledger.year - 1
    )
}

/// 결과를 저장한다. 원천 파일을 덮어쓰지 않고, 임시 파일에 다 쓴 뒤 바꿔 넣는다.
pub fn save(path: &Path, ledger: &Ledger, sources: &[Sheet], overwrite: bool) -> Result<(), String> {
    let full = std::path::absolute(path).map_err(|e| e.to_string())?;
    let ext_ok = full.extension().and_then(|e| e.to_str()).is_some_and(|e| e.eq_ignore_ascii_case("xlsx"));
    if !ext_ok {
        return Err("결과 파일 확장자는 .xlsx여야 합니다.".into());
    }
    let same = |a: &Path| a.to_string_lossy().to_lowercase() == full.to_string_lossy().to_lowercase();
    if sources.iter().any(|s| same(&s.path)) {
        return Err("원천 파일과 다른 이름으로 저장하세요.".into());
    }
    if !overwrite && full.exists() {
        return Err("같은 이름의 결과 파일이 있습니다.".into());
    }
    let bytes = workbook_bytes(ledger)?;
    let dir = full.parent().ok_or("저장할 폴더를 찾을 수 없습니다.")?;
    let tmp = dir.join(format!(".taxloom-{}.tmp", std::process::id()));
    let result = std::fs::write(&tmp, &bytes).and_then(|()| std::fs::rename(&tmp, &full));
    if result.is_err() {
        let _ = std::fs::remove_file(&tmp);
    }
    result.map_err(|e| format!("결과 엑셀을 저장할 수 없습니다: {e}"))
}
