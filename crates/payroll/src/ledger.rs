//! 원천 자료를 월별 집계로 모은다. 원본 `Ledger` 클래스와 같은 순서·같은 규칙이다.
//!
//! 열 번호(c)는 결과 양식의 열(A=1 … X=24)과 같다.
//! 2 급여 인원, 3 지급액, 4 신고서, 5·6 급여 소득세·지방세, 7·8 퇴사 인원·누적급여,
//! 9·10 퇴사 소득세·지방세, 11 식대(제출비과세), 12 자가운전(미제출비과세),
//! 13~16 일용직, 17~20 사업소득, 21~24 기타소득(인원·지급액·소득세·지방세).

use std::collections::{HashMap, HashSet};
use std::sync::LazyLock;

use chrono::{Datelike, NaiveDate, NaiveDateTime};
use regex::Regex;

use crate::review::{Employee, EmployeeMonth};
use crate::source::{BUSINESS, DAILY, EXITS, MONTHLY, OTHER, RETIREMENT, Sheet, TYPES, num};

pub const LABELS: [&str; 24] = [
    "월",
    "급여 인원",
    "급여 지급액",
    "신고서",
    "급여 소득세",
    "급여 지방세",
    "퇴사 인원",
    "퇴사 누적급여",
    "퇴사 소득세",
    "퇴사 지방세",
    "식대(제출)",
    "자가운전(미제출)",
    "일용 인원",
    "일용 지급액",
    "일용 소득세",
    "일용 지방세",
    "사업 인원",
    "사업 지급액",
    "사업 소득세",
    "사업 지방세",
    "기타 인원",
    "기타 지급액",
    "기타 소득세",
    "기타 지방세",
];

/// 결과 시트에 넣는 단일 칸(연말정산 세액, 연말 대조 등)
pub const EXTRA_KEYS: [&str; 13] =
    ["D13", "D20", "D1", "E1", "F1", "E2", "F2", "H22", "H23", "I23", "J23", "H24", "H25"];

pub type Grid = [[Option<i64>; 25]; 13];

/// 중도퇴사자 목록의 한 사람과 급여대장에서 찾은 퇴사월(마지막 등재월)
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Exit {
    pub code: String,
    pub name: String,
    pub month: Option<u32>,
    /// 급여대장에서 찾은 사원의 사원코드
    pub employee: Option<String>,
    /// 퇴직소득 자료의 [퇴직금, 퇴직소득세, 퇴직지방소득세]. 자료가 없으면 None(빈칸).
    pub retirement: Option<[i64; 3]>,
}

/// 사업소득·기타소득을 귀속월로 다시 모은 값. 귀속년월과 지급월이 다른 건이 있을 때만 만든다.
/// 결과 표에서 그 소득을 귀속월 기준 행에 놓는 데 쓴다(원천징수이행상황신고서만 지급월 기준).
#[derive(Debug, Clone, PartialEq, Default)]
pub struct Attributed {
    /// [행][인원·지급액·소득세·지방세]. 0행은 전년도 이전 귀속분(결과의 맨 위 줄), 1~12행은 그해 귀속월.
    pub v: [[Option<i64>; 4]; 13],
    /// 귀속년월과 지급월이 다른 건. 원천징수이행상황신고서(지급월 기준)와 대조할 때 옮겨 볼 건이다.
    pub moved: Vec<Moved>,
    /// 반기 신고에서 지급 반기와 놓인 행의 반기가 다른 건(귀속과 지급이 같은 6월분도 6~11월 묶음에 놓여 들어간다)
    pub crossing: Vec<Moved>,
}

/// 귀속 행의 반기: 0행·1~5월은 상반기 지급(1), 6~11월은 하반기 지급(2), 12월은 다음 해 지급(3)
fn attributed_half(row: usize) -> u8 {
    match row {
        0..=5 => 1,
        6..=11 => 2,
        _ => 3,
    }
}

/// 귀속월 배치에서 따로 알리는 한 건(귀속년월, 지급일, 지급액)
#[derive(Debug, Clone, PartialEq)]
pub struct Moved {
    /// 귀속년월
    pub year: i32,
    pub month: u32,
    pub paid: NaiveDate,
    /// 지급액
    pub amount: i64,
}

/// 같은 사원코드인지(앞의 0은 보지 않는다)
fn same_code(a: &str, b: &str) -> bool {
    a == b || (!a.is_empty() && a.trim_start_matches('0') == b.trim_start_matches('0'))
}

#[derive(Debug, Clone, PartialEq)]
pub struct Ledger {
    /// [월][열]. 0열은 쓰지 않는다. 0행은 전년도 12월(귀속) 급여대장(익월지급용, 넣었을 때만).
    pub v: Grid,
    /// `EXTRA_KEYS` 순서의 단일 칸 값
    pub extra: Vec<(&'static str, Option<i64>)>,
    pub notes: Vec<String>,
    /// 급여대장 파일명의 사업장명(`사업장명-YYYYMM.xlsx`)
    pub employer: String,
    /// 중도퇴사자 목록(퇴사월 순)
    pub exits: Vec<Exit>,
    /// 중도퇴사자 목록 파일을 넣었는지(비어 있어도 대조한다)
    pub exits_given: bool,
    /// 퇴직소득 자료에 있지만 중도퇴사자 목록에 없는 사람(코드, 성명)
    pub retirement_unmatched: Vec<(String, String)>,
    /// 반기 신고면 true(반기별 집계), 월별 신고면 false(월별 집계). 결과 엑셀의 시트 모양을 정한다.
    pub semiannual: bool,
    /// 급여를 다음 달에 지급(귀속월 ≠ 지급월)하면 true. 반기 신고에서만 쓴다. 급여 열은 귀속월 기준으로 두고
    /// 맨 위에 전년도 12월(귀속) 한 줄(`v[0]`)을 더하며, 반기 계는 1~5월·6~11월이 된다.
    pub deferred: bool,
    pub year: i32,
    pub day_records: i64,
    pub biz_records: i64,
    pub other_records: i64,
    pub continuing_meals: i64,
    pub continuing_taxable_pay: i64,
    pub has_daily: bool,
    pub has_business: bool,
    pub has_other: bool,
    /// 사업소득(0)·기타소득(1)의 귀속월 기준 값. 귀속과 지급이 다른 건이 있을 때만 있다.
    pub attributed: [Option<Attributed>; 2],
    /// [월][소득세·지방세] 급여대장의 월 세목 합계(퇴사분 포함)
    pub net: [[Option<i64>; 2]; 13],
    /// 급여대장에 나온 사원(처음 나온 순서)
    pub employees: Vec<Employee>,
}

static RE_ID_SEPARATORS: LazyLock<Regex> = LazyLock::new(|| Regex::new(r"[\s-]").unwrap());
static RE_YEAR_MONTH: LazyLock<Regex> = LazyLock::new(|| Regex::new(r"^(\d{4})[-./]?(\d{1,2})$").unwrap());
static RE_SERIAL: LazyLock<Regex> = LazyLock::new(|| Regex::new(r"^\d{4,5}(\.\d+)?$").unwrap());
static RE_DATE_LOOSE: LazyLock<Regex> = LazyLock::new(|| Regex::new(r"^(\d{4})([-/])(\d{1,2})[-/](\d{1,2})$").unwrap());
static RE_DATE_DOT: LazyLock<Regex> = LazyLock::new(|| Regex::new(r"^(\d{4})\.(\d{2})\.(\d{2})$").unwrap());
static RE_DATE_COMPACT: LazyLock<Regex> = LazyLock::new(|| Regex::new(r"^(\d{4})(\d{2})(\d{2})$").unwrap());
static RE_DATE_TIME: LazyLock<Regex> =
    LazyLock::new(|| Regex::new(r"^(\d{4})-(\d{2})-(\d{2})[T ](\d{2}):(\d{2}):(\d{2})$").unwrap());

/// 원본이 받는 지급일 형식: 엑셀 일련번호, `yyyy-M-d`, `yyyy/M/d`, `yyyy.MM.dd`, `yyyyMMdd`, 날짜·시각
fn parse_pay_date(v: &str, date1904: bool) -> Option<NaiveDate> {
    if RE_SERIAL.is_match(v) {
        let serial: f64 = v.parse().ok()?;
        let serial = serial + if date1904 { 1462.0 } else { 0.0 };
        let base = NaiveDate::from_ymd_opt(1899, 12, 30)?;
        return base.checked_add_signed(chrono::Duration::days(serial.floor() as i64));
    }
    let ymd = |y: &str, m: &str, d: &str| NaiveDate::from_ymd_opt(y.parse().ok()?, m.parse().ok()?, d.parse().ok()?);
    if let Some(c) = RE_DATE_LOOSE.captures(v) {
        // `yyyy-M-d`와 `yyyy/M/d`: 구분자는 앞뒤가 같아야 한다.
        let sep = &c[2];
        let second_sep = v[c.get(3)?.end()..].chars().next()?;
        if second_sep.to_string() != sep {
            return None;
        }
        return ymd(&c[1], &c[3], &c[4]);
    }
    if let Some(c) = RE_DATE_DOT.captures(v).or_else(|| RE_DATE_COMPACT.captures(v)) {
        return ymd(&c[1], &c[2], &c[3]);
    }
    if let Some(c) = RE_DATE_TIME.captures(v) {
        let date = ymd(&c[1], &c[2], &c[3])?;
        let t = chrono::NaiveTime::from_hms_opt(c[4].parse().ok()?, c[5].parse().ok()?, c[6].parse().ok()?)?;
        return Some(NaiveDateTime::new(date, t).date());
    }
    None
}

/// 귀속년월(`yyyy-MM`, `yyyyMM`, `yyyy.MM`, 날짜)을 (연, 월)로
fn parse_year_month(v: &str, date1904: bool) -> Option<(i32, u32)> {
    if let Some(c) = RE_YEAR_MONTH.captures(v) {
        let (y, m): (i32, u32) = (c[1].parse().ok()?, c[2].parse().ok()?);
        return (1..=12).contains(&m).then_some((y, m));
    }
    parse_pay_date(v, date1904).map(|d| (d.year(), d.month()))
}

/// .NET `Int32.TryParse`: 앞뒤 공백과 앞쪽 부호를 허용한다.
fn parse_int(s: &str) -> Option<i64> {
    let t = s.trim();
    let body = t.strip_prefix(['+', '-']).unwrap_or(t);
    if body.is_empty() || !body.chars().all(|c| c.is_ascii_digit()) {
        return None;
    }
    let v: i64 = t.parse().ok()?;
    if v < i64::from(i32::MIN) || v > i64::from(i32::MAX) {
        return None;
    }
    Some(v)
}

impl Ledger {
    fn empty() -> Self {
        Self {
            v: [[None; 25]; 13],
            extra: EXTRA_KEYS.iter().map(|k| (*k, None)).collect(),
            notes: Vec::new(),
            employer: String::new(),
            exits: Vec::new(),
            exits_given: false,
            retirement_unmatched: Vec::new(),
            semiannual: true,
            deferred: false,
            year: 0,
            day_records: 0,
            biz_records: 0,
            other_records: 0,
            continuing_meals: 0,
            continuing_taxable_pay: 0,
            has_daily: false,
            has_business: false,
            has_other: false,
            attributed: [None, None],
            net: [[None; 2]; 13],
            employees: Vec::new(),
        }
    }

    pub fn extra(&self, key: &str) -> Option<i64> {
        self.extra.iter().find(|(k, _)| *k == key).and_then(|(_, v)| *v)
    }

    pub fn set_extra(&mut self, key: &str, value: Option<i64>) {
        if let Some((_, v)) = self.extra.iter_mut().find(|(k, _)| *k == key) {
            *v = value;
        }
    }

    /// 확인 사항을 더한다. 같은 문구는 한 번만 넣는다.
    fn note(&mut self, message: String) {
        if !self.notes.contains(&message) {
            self.notes.push(message);
        }
    }

    fn add_extra(&mut self, key: &str, value: i64) {
        let cur = self.extra(key).unwrap_or(0);
        self.set_extra(key, Some(cur + value));
    }

    /// 열의 연간 합계(빈칸은 0)
    pub fn annual(&self, c: usize) -> i64 {
        (1..=12).map(|m| self.v[m][c].unwrap_or(0)).sum()
    }

    fn add(&mut self, m: usize, c: usize, v: i64) -> Result<(), String> {
        let cur = self.v[m][c].unwrap_or(0);
        self.v[m][c] = Some(cur.checked_add(v).ok_or("금액 합계가 너무 큽니다.")?);
        Ok(())
    }

    /// 원천 파일들로 집계한다. 월별 급여대장 12개가 필요하고, 다른 소득 자료는 유형별로 1개까지다.
    /// 익월지급용 전년도 12월 급여대장을 더 넣을 수 있다(`v[0]`).
    pub fn build(sources: &[Sheet]) -> Result<Ledger, String> {
        let mut monthly: Vec<&Sheet> = sources.iter().filter(|s| s.kind == MONTHLY).collect();
        let year = monthly.iter().map(|s| s.payroll_year).max().unwrap_or(0);
        let is_prior = |s: &Sheet| s.payroll_year == year - 1 && s.month == 12;
        let prior: Vec<&Sheet> = monthly.iter().copied().filter(|s| is_prior(s)).collect();
        monthly.retain(|s| !is_prior(s));
        monthly.sort_by_key(|s| s.month);
        let distinct: HashSet<u32> = monthly.iter().map(|s| s.month).collect();
        let count = |kind: &str| sources.iter().filter(|s| s.kind == kind).count();
        if monthly.len() != 12
            || distinct.len() != 12
            || count(DAILY) > 1
            || count(BUSINESS) > 1
            || count(OTHER) > 1
            || count(EXITS) > 1
            || count(RETIREMENT) > 1
            || sources.iter().any(|s| !TYPES.contains(&s.kind))
        {
            return Err(
                "월별 급여대장 1~12월을 선택하세요. 일용직·사업소득·기타소득 자료는 유형별로 1개까지 추가할 수 있습니다."
                    .into(),
            );
        }
        if monthly.iter().any(|s| s.payroll_year != monthly[0].payroll_year || s.employer != monthly[0].employer) {
            return Err("월별 급여대장의 사업장 또는 연도가 서로 다릅니다.".into());
        }
        let mut data = Ledger::empty();
        data.year = monthly[0].payroll_year;
        data.employer = monthly[0].employer.clone();
        data.read_months(&monthly)?;
        if let Some(prior) = prior.first() {
            if prior.employer != data.employer {
                return Err("월별 급여대장의 사업장 또는 연도가 서로 다릅니다.".into());
            }
            data.read_prior_december(prior)?;
        }
        if let Some(daily) = sources.iter().find(|s| s.kind == DAILY) {
            data.has_daily = true;
            data.daily(daily)?;
        }
        if let Some(business) = sources.iter().find(|s| s.kind == BUSINESS) {
            data.has_business = true;
            data.income(business, false)?;
        }
        if let Some(other) = sources.iter().find(|s| s.kind == OTHER) {
            data.has_other = true;
            data.income(other, true)?;
        }
        if let Some(exits) = sources.iter().find(|s| s.kind == EXITS) {
            data.read_exits(exits)?;
        }
        if let Some(retirement) = sources.iter().find(|s| s.kind == RETIREMENT) {
            data.read_retirement(retirement)?;
        }
        Ok(data)
    }

    /// 중도퇴사자 목록의 사원을 사원코드(없으면 성명)로 급여대장에서 찾아 퇴사월을 붙인다.
    /// 퇴사월은 원본 규칙으로 추정한 퇴사월, 없으면 마지막 등재월이다.
    fn read_exits(&mut self, s: &Sheet) -> Result<(), String> {
        let code_col = s.need(1, "Code")?;
        let name_col = s.need(1, "사원명")?;
        let mut exits = Vec::new();
        for row in s.rows_after(1) {
            let code = s.at(row, code_col).to_string();
            let name = s.at(row, name_col).to_string();
            if code.is_empty() && name.is_empty() {
                continue;
            }
            let found = self
                .employees
                .iter()
                .find(|e| !code.is_empty() && same_code(&e.code, &code))
                .or_else(|| self.employees.iter().find(|e| e.name == name));
            let month = found
                .and_then(|e| e.inferred_exit.or_else(|| (1..=12u32).rev().find(|&m| e.months[m as usize].is_some())));
            let employee = found.map(|e| e.code.clone());
            exits.push(Exit { code, name, month, employee, retirement: None });
        }
        exits.sort_by_key(|e| e.month.unwrap_or(13));
        self.exits = exits;
        self.exits_given = true;
        Ok(())
    }

    /// 퇴직소득 자료의 퇴직금·소득세·지방소득세를 중도퇴사자 목록의 사람에게 붙인다(사원코드, 없으면 성명).
    /// 사원코드가 빈 행(맨 아래 순인원 합계 등)은 건너뛴다.
    fn read_retirement(&mut self, s: &Sheet) -> Result<(), String> {
        let code_col = s.need(1, "Code")?;
        let name_col = s.need(1, "사원명")?;
        let cols = [s.need(1, "퇴직금")?, s.need(1, "소득세")?, s.need(1, "지방소득세")?];
        for row in s.rows_after(1) {
            let code = s.at(row, code_col).to_string();
            let name = s.at(row, name_col).to_string();
            if code.is_empty() {
                continue;
            }
            let values = [s.money(row, cols[0], false)?, s.money(row, cols[1], false)?, s.money(row, cols[2], false)?];
            let found = self
                .exits
                .iter_mut()
                .position(|x| same_code(&x.code, &code))
                .or_else(|| self.exits.iter().position(|x| !name.is_empty() && x.name == name));
            match found {
                Some(i) => {
                    let total = self.exits[i].retirement.get_or_insert([0; 3]);
                    for (t, v) in total.iter_mut().zip(values) {
                        *t += v;
                    }
                }
                None => self.retirement_unmatched.push((code, name)),
            }
        }
        Ok(())
    }

    /// 전년도 12월(귀속) 급여대장이 있는지(익월지급 결과에 꼭 필요)
    pub fn has_prior_december(&self) -> bool {
        self.v[0][3].is_some()
    }

    /// 익월지급 업체의 전년도 12월(귀속) 급여대장을 `v[0]`에 모은다. 결과 시트 맨 위 한 줄로만 쓰고
    /// 계·총계에는 넣지 않는다. 퇴사 추정은 12월 규칙과 같다: 올해 대장에 다시 나오지 않고 일반 세목에
    /// 음수 환급이 있으면 중도퇴사(G·I·J열). 누적 지급액(H열)은 전년도 자료가 없어 비운다.
    fn read_prior_december(&mut self, s: &Sheet) -> Result<(), String> {
        let label = "전년도 12월 급여대장";
        let code = s.need(1, "사원코드")?;
        let name = s.need(1, "사원명")?;
        let pay = s.need(2, "지급액계")?;
        let meal = s.header(2, "식대");
        let mut driving: Vec<u32> = Vec::new();
        for c in [s.header(2, "자가운전"), s.header(2, "자가운전보조비")] {
            if c > 0 && !driving.contains(&c) {
                driving.push(c);
            }
        }
        let taxes = [s.need(2, "소득세")?, s.need(2, "지방소득세")?];
        let current: HashSet<&str> = self.employees.iter().map(|e| e.code.as_str()).collect();
        let mut ids: HashSet<String> = HashSet::new();
        let (mut paid, mut count, mut meals, mut vehicles, mut leavers) = (0i64, 0i64, 0i64, 0i64, 0i64);
        let (mut combined, mut exit) = ([0i64; 2], [0i64; 2]);
        let mut total = 0u32;
        for row in s.rows_after(2) {
            let id = s.at(row, code).to_string();
            if id.replace(' ', "") == "합계" {
                if total != 0 {
                    return Err(s.err(row, "합계 행이 중복됐습니다."));
                }
                total = row;
                continue;
            }
            if id.is_empty() || s.at(row, name).is_empty() || !ids.insert(id.clone()) {
                return Err(s.err(row, "사원코드·성명 또는 중복 행을 확인하세요."));
            }
            let gross = s.money(row, pay, true)?;
            paid += gross;
            if gross > 0 {
                count += 1;
            }
            meals += s.money(row, meal, false)?;
            for &c in &driving {
                vehicles += s.money(row, c, false)?;
            }
            let line = [s.money(row, taxes[0], false)?, s.money(row, taxes[1], false)?];
            let leaver = !current.contains(id.as_str()) && line.iter().any(|v| *v < 0);
            if leaver {
                leavers += 1;
            }
            for t in 0..2 {
                combined[t] += line[t];
                if leaver && line[t] < 0 {
                    exit[t] += line[t];
                }
            }
        }
        let mismatch = total == 0
            || s.money(total, pay, true)? != paid
            || s.money(total, taxes[0], true)? != combined[0]
            || s.money(total, taxes[1], true)? != combined[1];
        if mismatch {
            return Err(format!("{label}의 지급액 또는 세액이 상세행 합계와 다릅니다."));
        }
        self.v[0][2] = Some(count);
        self.v[0][3] = Some(paid);
        self.v[0][7] = Some(leavers);
        self.v[0][11] = Some(meals);
        self.v[0][12] = Some(vehicles);
        for t in 0..2 {
            self.net[0][t] = Some(combined[t]);
            self.v[0][9 + t] = Some(exit[t]);
            self.v[0][5 + t] = Some(combined[t] - exit[t]);
        }
        Ok(())
    }

    fn read_months(&mut self, monthly: &[&Sheet]) -> Result<(), String> {
        let mut cumulative: HashMap<String, i64> = HashMap::new();
        let mut index: HashMap<String, usize> = HashMap::new();
        let mut employee_meals: HashMap<String, i64> = HashMap::new();
        let mut last: HashMap<String, u32> = HashMap::new();
        for sheet in monthly {
            let code = sheet.need(1, "사원코드")?;
            for row in sheet.rows_after(2) {
                last.insert(sheet.at(row, code).to_string(), sheet.month);
            }
        }
        let mut has_year_end = false;
        for s in monthly {
            let m = s.month as usize;
            let code = s.need(1, "사원코드")?;
            let name = s.need(1, "사원명")?;
            let pay = s.need(2, "지급액계")?;
            let meal = s.header(2, "식대");
            // 내보낸 파일에 따라 짧은 이름과 긴 이름이 모두 쓰인다.
            let mut driving: Vec<u32> = Vec::new();
            for c in [s.header(2, "자가운전"), s.header(2, "자가운전보조비")] {
                if c > 0 && !driving.contains(&c) {
                    driving.push(c);
                }
            }
            let unclassified = s.header(2, "기타비과세");
            let (mut meals, mut vehicles, mut unassigned) = (0i64, 0i64, 0i64);
            let taxes = [s.need(2, "소득세")?, s.need(2, "지방소득세")?];
            let annual = [s.header(2, "연말정산소득세"), s.header(2, "연말정산지방소득세")];
            if (annual[0] == 0) != (annual[1] == 0) {
                return Err(s.err(2, "연말정산 세목 열을 확인하세요."));
            }
            has_year_end |= annual[0] > 0;
            let mut ids: HashSet<String> = HashSet::new();
            let (mut paid, mut count, mut candidates, mut candidate_pay, mut without_refund, mut without_refund_pay) =
                (0i64, 0i64, 0i64, 0i64, 0i64, 0i64);
            let mut combined = [0i64; 2];
            let mut exit = [0i64; 2];
            let mut total = 0u32;
            for row in s.rows_after(2) {
                let id = s.at(row, code).to_string();
                if id.replace(' ', "") == "합계" {
                    if total != 0 {
                        return Err(s.err(row, "합계 행이 중복됐습니다."));
                    }
                    total = row;
                    continue;
                }
                if id.is_empty() || s.at(row, name).is_empty() || !ids.insert(id.clone()) {
                    return Err(s.err(row, "사원코드·성명 또는 중복 행을 확인하세요."));
                }
                let gross = s.money(row, pay, true)?;
                let mut vehicle = 0i64;
                for &c in &driving {
                    vehicle += s.money(row, c, false)?;
                }
                meals += s.money(row, meal, false)?;
                vehicles += vehicle;
                let meal_now = s.money(row, meal, false)?;
                *employee_meals.entry(id.clone()).or_insert(0) += meal_now;
                unassigned += s.money(row, unclassified, false)?.abs();
                paid += gross;
                if gross > 0 {
                    count += 1;
                }
                *cumulative.entry(id.clone()).or_insert(0) += gross - vehicle;
                let line = [s.money(row, taxes[0], false)?, s.money(row, taxes[1], false)?];
                let refund = line.iter().any(|v| *v < 0);
                let last_row = last[&id] == s.month;
                let inferred_exit = last_row && (m < 12 || refund);
                let e = *index.entry(id.clone()).or_insert_with(|| {
                    self.employees.push(Employee {
                        code: id.clone(),
                        name: s.at(row, name).to_string(),
                        months: [None; 13],
                        inferred_exit: None,
                    });
                    self.employees.len() - 1
                });
                self.employees[e].months[m] = Some(EmployeeMonth { gross, vehicle, meal: meal_now, tax: line });
                if inferred_exit {
                    self.employees[e].inferred_exit = Some(s.month);
                }
                if m == 12 && !inferred_exit {
                    self.continuing_meals += employee_meals[&id];
                    self.continuing_taxable_pay += cumulative[&id] - employee_meals[&id];
                }
                if inferred_exit {
                    candidates += 1;
                    candidate_pay += cumulative[&id];
                    if !refund {
                        without_refund += 1;
                        without_refund_pay += cumulative[&id];
                    }
                }
                if refund && !last_row {
                    self.note(format!(
                        "{m}월 환급 후 이후 대장에도 등재된 사례가 있어 해당 세액은 일반 급여에 포함했습니다."
                    ));
                }
                for t in 0..2 {
                    combined[t] += line[t];
                    if inferred_exit && line[t] < 0 {
                        exit[t] += line[t];
                    }
                    if annual[t] != 0 {
                        let value = s.money(row, annual[t], false)?;
                        let dest = format!("{}{}", if t == 0 { "E" } else { "F" }, if value >= 0 { "1" } else { "2" });
                        self.add_extra(&dest, value);
                    }
                }
            }
            let mismatch = total == 0 || s.money(total, pay, true)? != paid || {
                let mut bad = false;
                for t in 0..2 {
                    if s.money(total, taxes[t], true)? != combined[t] {
                        bad = true;
                        break;
                    }
                }
                bad
            };
            if mismatch {
                return Err(format!("{m}월 급여대장의 지급액 또는 세액이 상세행 합계와 다릅니다."));
            }
            let allowance_mismatch = s.money(total, meal, false)? != meals || {
                let mut total_vehicles = 0i64;
                for &c in &driving {
                    total_vehicles += s.money(total, c, false)?;
                }
                total_vehicles != vehicles
            };
            if allowance_mismatch {
                return Err(s.err(total, "비과세 수당 합계가 상세행 합계와 다릅니다."));
            }
            self.v[m][11] = Some(meals);
            self.v[m][12] = Some(vehicles);
            if unassigned != 0 {
                self.notes.push(format!(
                    "{m}월 기타비과세 금액은 식대·자가운전 분류에 포함하지 않았습니다. 별도 확인하세요."
                ));
            }
            self.v[m][3] = Some(paid);
            self.v[m][2] = Some(count);
            self.v[m][7] = Some(candidates);
            self.v[m][8] = Some(candidate_pay);
            for t in 0..2 {
                self.net[m][t] = Some(combined[t]);
                self.v[m][9 + t] = Some(exit[t]);
                self.v[m][5 + t] = Some(combined[t] - exit[t]);
            }
            if without_refund > 0 {
                self.notes.push(format!(
                    "{m}월 퇴사 추정 {candidates}명 중 {without_refund}명은 환급 없이 이후 대장에서 빠진 경우입니다. 해당 누적급여 {}원.",
                    num(without_refund_pay)
                ));
            }
        }
        if has_year_end {
            for a in ["E1", "F1", "E2", "F2"] {
                if self.extra(a).is_none() {
                    self.set_extra(a, Some(0));
                }
            }
        }
        self.set_extra("H22", Some(self.continuing_meals));
        self.set_extra("H23", Some(self.continuing_taxable_pay));
        Ok(())
    }

    fn daily(&mut self, s: &Sheet) -> Result<(), String> {
        let month = s.need(1, "지급월")?;
        let id = s.need(1, "주민등록번호")?;
        let person = s.need(1, "성명")?;
        let gross = s.need(1, "총지급액(과세소득)")?;
        let tax = s.need(2, "소득세")?;
        let local = s.need(2, "지방소득세")?;
        let exempt = s.need(1, "비과세소득")?;
        let mut people: HashSet<String> = HashSet::new();
        let mut other = 0i64;
        for m in 1..=12 {
            for c in 13..=16 {
                self.v[m][c] = Some(0);
            }
        }
        for row in s.rows_after(2) {
            let raw = s.at(row, month).trim_end_matches('월');
            let m = match parse_int(raw) {
                Some(m) if (1..=12).contains(&m) => m as usize,
                _ => return Err(s.err(row, "지급월은 1~12여야 합니다.")),
            };
            let key = self.person_key(s, row, id, person)?;
            if people.insert(format!("{m}/{key}")) {
                self.add(m, 13, 1)?;
            }
            let g = s.money(row, gross, true)?;
            self.add(m, 14, g)?;
            let t = s.money(row, tax, false)?;
            self.add(m, 15, t)?;
            let l = s.money(row, local, false)?;
            self.add(m, 16, l)?;
            other += s.money(row, exempt, false)?.abs();
            self.day_records += 1;
        }
        if other != 0 {
            self.notes.push("일용직 비과세소득이 있습니다. 일용 지급액은 원천의 과세소득만 합산했습니다.".into());
        }
        Ok(())
    }

    fn person_key(&mut self, s: &Sheet, row: u32, id: u32, name: u32) -> Result<String, String> {
        let a = RE_ID_SEPARATORS.replace_all(s.at(row, id), "").into_owned();
        let b = s.at(row, name);
        if b.is_empty() {
            return Err(s.err(row, "소득자 성명이 누락됐습니다."));
        }
        // 식별번호를 비워 내려받은 자료는 성명으로 구분한다(원본 Payroll은 오류로 멈췄다).
        if a.is_empty() {
            let message = format!(
                "{}에 식별번호가 없는 행은 성명으로 구분했습니다. 동명이인이면 해당 월의 인원을 확인하세요.",
                s.kind
            );
            self.note(message);
            return Ok(format!("/{b}"));
        }
        if a.contains('*') || a.contains('●') {
            let message = format!(
                "{}의 가린 식별번호는 성명과 함께 구분했습니다. 동명이인이면 해당 월의 인원을 확인하세요.",
                s.kind
            );
            self.note(message);
            return Ok(format!("{a}/{b}"));
        }
        Ok(a)
    }

    fn income(&mut self, s: &Sheet, other: bool) -> Result<(), String> {
        let name = s.need(1, "소득자명")?;
        let id = s.need(1, if other { "주민(사업자)등록번호" } else { "주민(외국인)등록번호" })? + 1;
        let date = s.need(1, "지급년월일")?;
        let gross = s.need(1, if other { "지급금액" } else { "지급액" })?;
        let tax = s.need(1, if other { "소득/법인세" } else { "소득세" })?;
        let local = s.need(1, "지방소득세")?;
        let attribution = s.header(1, "귀속년월");
        let dest = if other { 21 } else { 17 };
        let mut attributed = Attributed::default();
        let mut attributed_people: HashSet<String> = HashSet::new();
        for m in 1..=12 {
            for c in dest..dest + 4 {
                self.v[m][c] = Some(0);
            }
        }
        let mut people: HashSet<String> = HashSet::new();
        let mut total_row = 0u32;
        // 다음 해 1월 지급분의 [지급액, 소득세, 지방세]. 지급월 기준 값에는 넣지 않지만 연간소득계에는 들어 있다.
        let mut later = [0i64; 3];
        let mut skipped = 0i64;
        for row in s.rows_after(1) {
            let category = s.at(row, id);
            if s.at(row, name).is_empty() && ["연간소득계", "소액징수계", "소액제외계"].contains(&category)
            {
                if category == "연간소득계" {
                    total_row = row;
                }
                continue;
            }
            let day = parse_pay_date(s.at(row, date), s.date1904).ok_or_else(|| s.err(row, "지급일을 확인하세요."))?;
            // 귀속과 지급이 다르면 자료를 1월~다음 해 1월 지급분으로 내려받는다(12월 귀속분을 다음 해 1월에 지급).
            let next_january = day.year() == self.year + 1 && day.month() == 1;
            if day.year() != self.year && !next_january {
                return Err(s.err(row, "지급연도가 섞여 있습니다. 한 연도씩 내보내세요."));
            }
            let m = day.month() as usize;
            let key = self.person_key(s, row, id, name)?;
            let g = s.money(row, gross, true)?;
            let t = s.money(row, tax, false)?;
            let l = s.money(row, local, false)?;
            if next_january {
                for (sum, x) in later.iter_mut().zip([g, t, l]) {
                    *sum = sum.checked_add(x).ok_or("금액 합계가 너무 큽니다.")?;
                }
            } else {
                if people.insert(format!("{m}/{key}")) {
                    self.add(m, dest, 1)?;
                }
                self.add(m, dest + 1, g)?;
                self.add(m, dest + 2, t)?;
                self.add(m, dest + 3, l)?;
            }
            // 귀속월 기준 값도 함께 모은다(귀속과 지급이 다른 건이 있을 때 결과 표에 쓴다).
            let raw = if attribution > 0 { s.at(row, attribution) } else { "" };
            let (ay, am) = match parse_year_month(raw, s.date1904) {
                Some(ym) => ym,
                None => {
                    if !raw.is_empty() {
                        let message = format!("{}의 귀속년월을 읽지 못한 행은 지급월을 귀속월로 보았습니다.", s.kind);
                        self.note(message);
                    }
                    (day.year(), day.month())
                }
            };
            if (ay, am) > (day.year(), day.month()) {
                return Err(s.err(row, "귀속년월이 지급일보다 늦습니다."));
            }
            if other {
                self.other_records += 1;
            } else {
                self.biz_records += 1;
            }
            if ay > self.year {
                // 귀속도 다음 해인 건은 이 해 자료가 아니다.
                skipped += 1;
                continue;
            }
            let ar = if ay == self.year { am as usize } else { 0 };
            let item = Moved { year: ay, month: am, paid: day, amount: g };
            let paid_half = if next_january {
                3
            } else if m <= 6 {
                1
            } else {
                2
            };
            if attributed_half(ar) != paid_half {
                attributed.crossing.push(item.clone());
            }
            if (ay, am) != (day.year(), day.month()) {
                attributed.moved.push(item);
            }
            if attributed_people.insert(format!("{ar}/{key}")) {
                attributed.v[ar][0] = Some(attributed.v[ar][0].unwrap_or(0) + 1);
            }
            for (i, x) in [g, t, l].into_iter().enumerate() {
                let cur = attributed.v[ar][i + 1].unwrap_or(0);
                attributed.v[ar][i + 1] = Some(cur.checked_add(x).ok_or("금액 합계가 너무 큽니다.")?);
            }
        }
        if total_row != 0
            && (self.annual(dest + 1) + later[0] != s.money(total_row, gross, false)?
                || self.annual(dest + 2) + later[1] != s.money(total_row, tax, false)?
                || self.annual(dest + 3) + later[2] != s.money(total_row, local, false)?)
        {
            return Err(s.err(total_row, "지급 상세와 연간소득계의 금액 또는 세액이 다릅니다."));
        }
        if !attributed.moved.is_empty() {
            for cell in attributed.v.iter_mut().flatten() {
                cell.get_or_insert(0);
            }
            self.notes.push(format!(
                "{}에 귀속년월과 지급월이 다른 건이 {}건 있습니다. 결과 표에서는 {}을 귀속월 기준으로 놓습니다(원천징수이행상황신고서는 지급월 기준).",
                s.kind,
                attributed.moved.len(),
                if other { "기타소득" } else { "사업소득" }
            ));
            self.attributed[usize::from(other)] = Some(attributed);
        }
        if skipped > 0 {
            self.notes.push(format!(
                "{}에서 귀속년월이 {}년인 다음 해 1월 지급분 {}건은 이 해 자료가 아니어서 뺐습니다.",
                s.kind,
                self.year + 1,
                skipped
            ));
        }
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn pay_dates() {
        let d = |s: &str| parse_pay_date(s, false).map(|d| d.to_string());
        assert_eq!(d("2024-10-31").as_deref(), Some("2024-10-31"));
        assert_eq!(d("2024-1-5").as_deref(), Some("2024-01-05"));
        assert_eq!(d("2024/1/5").as_deref(), Some("2024-01-05"));
        assert_eq!(d("2024.01.05").as_deref(), Some("2024-01-05"));
        assert_eq!(d("2024.1.5"), None);
        assert_eq!(d("20240105").as_deref(), Some("2024-01-05"));
        assert_eq!(d("2024-01-05T13:00:00").as_deref(), Some("2024-01-05"));
        assert_eq!(d("2024-01-05 13:00:00").as_deref(), Some("2024-01-05"));
        assert_eq!(d("2024-1/5"), None);
        assert_eq!(d("45296").as_deref(), Some("2024-01-05"));
        assert_eq!(d("45296.5").as_deref(), Some("2024-01-05"));
        assert_eq!(parse_pay_date("43834", true).map(|d| d.to_string()).as_deref(), Some("2024-01-05"));
        assert_eq!(d("2024-02-30"), None);
    }

    #[test]
    fn month_numbers() {
        assert_eq!(parse_int("5"), Some(5));
        assert_eq!(parse_int("05"), Some(5));
        assert_eq!(parse_int(" 5 "), Some(5));
        assert_eq!(parse_int("+5"), Some(5));
        assert_eq!(parse_int("5a"), None);
        assert_eq!(parse_int(""), None);
    }
}
