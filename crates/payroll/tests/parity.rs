//! 원본 Payroll(C#)과의 비교. `fixtures/<묶음>`의 가짜 원천 자료를 원본이 처리한 결과
//! (`expected.xlsx` 또는 `expected-error.txt`, tools/payroll-parity로 생성)와 Rust 결과를 맞춘다.

mod support;

use std::path::{Path, PathBuf};

fn fixtures() -> PathBuf {
    PathBuf::from(env!("CARGO_MANIFEST_DIR")).join("tests/fixtures")
}

fn inputs(dir: &Path) -> Vec<PathBuf> {
    let mut v: Vec<PathBuf> = std::fs::read_dir(dir)
        .unwrap()
        .map(|e| e.unwrap().path())
        .filter(|p| p.extension().is_some_and(|e| e == "xlsx") && p.file_name().unwrap() != "expected.xlsx")
        .collect();
    v.sort();
    v
}

/// 원본 `--generate`와 같은 순서: 모든 파일을 읽은 뒤 집계한다.
fn generate(dir: &Path) -> Result<Vec<u8>, String> {
    let sources = inputs(dir).iter().map(|p| payroll::Sheet::read(p)).collect::<Result<Vec<_>, _>>()?;
    let ledger = payroll::Ledger::build(&sources)?;
    payroll::workbook_bytes(&ledger)
}

#[test]
fn every_fixture_matches_original() {
    let mut checked = 0;
    let mut dirs: Vec<PathBuf> =
        std::fs::read_dir(fixtures()).unwrap().map(|e| e.unwrap().path()).filter(|p| p.is_dir()).collect();
    dirs.sort();
    for dir in dirs {
        let name = dir.file_name().unwrap().to_string_lossy().into_owned();
        let result = generate(&dir);
        if let Ok(expected) = std::fs::read(dir.join("expected.xlsx")) {
            let actual = result.unwrap_or_else(|e| panic!("{name}: 원본은 성공했는데 오류: {e}"));
            let diffs = support::compare(&expected, &actual);
            assert!(diffs.is_empty(), "{name}: 원본과 다름\n{}", diffs.join("\n"));
        } else {
            let expected = std::fs::read_to_string(dir.join("expected-error.txt")).unwrap();
            let err = result.err().unwrap_or_else(|| panic!("{name}: 원본은 오류인데 결과가 나옴"));
            assert_eq!(err, expected.trim_end(), "{name}: 오류 문구");
        }
        checked += 1;
    }
    assert!(checked >= 6, "비교한 묶음 {checked}개");
}

#[test]
fn comparator_notices_differences() {
    let a = std::fs::read(fixtures().join("full/expected.xlsx")).unwrap();
    let b = std::fs::read(fixtures().join("payroll_only/expected.xlsx")).unwrap();
    assert!(!support::compare(&a, &b).is_empty());
    assert!(support::compare(&a, &a).is_empty());
}

fn ledger(dir: &str) -> payroll::Ledger {
    let sources: Vec<_> = inputs(&fixtures().join(dir)).iter().map(|p| payroll::Sheet::read(p).unwrap()).collect();
    payroll::Ledger::build(&sources).unwrap()
}

#[test]
fn employees_to_check_are_flagged() {
    use payroll::Flag;
    let l = ledger("full");
    let flags = |code: &str| l.employees.iter().find(|e| e.code == code).unwrap().flags();
    assert_eq!(flags("101"), vec![]);
    assert_eq!(flags("102"), vec![], "환급하며 퇴사한 경우는 확인할 것이 없다");
    assert_eq!(flags("103"), vec![Flag::LeftWithoutRefund(8)]);
    assert_eq!(flags("104"), vec![Flag::DecemberRefund]);
    assert_eq!(flags("105"), vec![Flag::ZeroPay(vec![6, 7])]);
    assert_eq!(flags("106"), vec![Flag::RefundThenStayed(2)]);
    assert_eq!(l.employees.iter().find(|e| e.code == "103").unwrap().inferred_exit, Some(8));
}

#[test]
fn guide_ends_with_employees_to_check() {
    let l = ledger("full");
    let guide = payroll::guide_lines(&l);
    let notes: Vec<&str> = guide.iter().filter(|(k, _)| k == payroll::REVIEW_KEY).map(|(_, v)| v.as_str()).collect();
    // 급여대장에 처음 나온 순서(104는 3월 입사)
    assert_eq!(
        notes,
        [
            "103 가상삼 · 8월 이후 환급 없이 대장에서 빠짐 → 8월 퇴사로 집계(휴직이면 8월 G·H열 확인)",
            "105 가상오 · 6월, 7월 지급액 0원 → 그 달 급여 인원에서 제외(B열)",
            "106 가상육 · 2월 환급 후에도 계속 등재 → 환급 세액을 2월 급여 세액에 포함(E·F열)",
            "104 가상사 · 12월 환급 → 12월 퇴사로 집계(연말정산 환급이면 12월 G~J열과 H22·H23 확인)",
        ]
    );
    // 맨 끝에 붙는다(원본 줄의 위치는 그대로).
    let first = guide.iter().position(|(k, _)| k == payroll::REVIEW_KEY).unwrap();
    assert!(guide[first..].iter().all(|(k, _)| k == payroll::REVIEW_KEY));

    // 급여대장만 있는 사업장: 4월에 환급 없이 빠진 사원
    let station = payroll::guide_lines(&ledger("payroll_only"));
    assert!(station.iter().any(|(k, v)| k == payroll::REVIEW_KEY && v.contains("4월 이후 환급 없이")));
}

fn part(bytes: &[u8], name: &str) -> String {
    let mut z = zip::ZipArchive::new(std::io::Cursor::new(bytes.to_vec())).unwrap();
    let mut text = String::new();
    std::io::Read::read_to_string(&mut z.by_name(name).unwrap(), &mut text).unwrap();
    text
}

/// 시트의 셀 주소 → (수식, 값 또는 글자)
fn cells(bytes: &[u8], name: &str) -> std::collections::BTreeMap<String, (String, String)> {
    let sheet = payroll::xml::parse(part(bytes, name).as_bytes()).unwrap();
    let shared: Vec<String> = payroll::xml::parse(part(bytes, "xl/sharedStrings.xml").as_bytes())
        .unwrap()
        .children_named("si")
        .map(|si| si.text())
        .collect();
    let mut out = std::collections::BTreeMap::new();
    for c in sheet.descendants("c") {
        let f = c.child("f").map(|f| f.text()).unwrap_or_default();
        let mut v = c.child("v").map(|v| v.text()).or_else(|| c.child("is").map(|i| i.text())).unwrap_or_default();
        if c.attr("t") == Some("s") {
            v = shared[v.parse::<usize>().unwrap()].clone();
        }
        out.insert(c.attr("r").unwrap().to_string(), (f, v));
    }
    out
}

fn value(cells: &std::collections::BTreeMap<String, (String, String)>, a: &str) -> String {
    cells.get(a).map(|(_, v)| v.clone()).unwrap_or_default()
}

const SHEET: &str = "xl/worksheets/sheet1.xml";

#[test]
fn employer_name_in_a1() {
    let l = ledger("full");
    assert_eq!((l.employer.as_str(), l.year), ("가상상사", 2024));
    let bytes = payroll::workbook_bytes(&l).unwrap();
    let text = part(&bytes, SHEET);
    assert!(text.contains(r#"<c r="A1" t="inlineStr"><is><t>가상상사</t></is></c>"#));
    // 병합하지 않고 A열 너비를 업체명에 맞춘다(짧으면 양식 너비 9, 아주 길면 24까지).
    assert!(!text.contains(r#"<mergeCell ref="A1:B1" />"#));
    let a_width = |l: &payroll::Ledger| {
        let text = part(&payroll::workbook_bytes(l).unwrap(), SHEET);
        let col = &text[text.find(r#"<col min="1" max="1""#).unwrap()..];
        let w = &col[col.find("width=\"").unwrap() + 7..];
        w[..w.find('"').unwrap()].to_string()
    };
    assert_eq!(a_width(&l), "9");
    let mut long = l.clone();
    long.employer = "주식회사 가상상사 본점".into();
    assert_eq!(a_width(&long), "22.75");
    long.employer = "주식회사 가상상사 아주 긴 이름의 본점".into();
    assert_eq!(a_width(&long), "24");
}

#[test]
fn one_result_sheet_per_filing_cycle() {
    // 반기 신고(기본): 반기별 시트 한 장과 작성 안내
    let half = ledger("full");
    assert!(half.semiannual);
    let half_bytes = payroll::workbook_bytes(&half).unwrap();
    let wb = part(&half_bytes, "xl/workbook.xml");
    assert!(wb.contains(r#"name="반기별""#) && !wb.contains(r#"name="월별""#), "{wb}");
    let mut z = zip::ZipArchive::new(std::io::Cursor::new(half_bytes.clone())).unwrap();
    assert!(z.by_name("xl/worksheets/sheet2.xml").is_err());
    assert!(
        part(&half_bytes, "docProps/app.xml").contains("<vt:lpstr>반기별</vt:lpstr><vt:lpstr>작성 안내</vt:lpstr>")
    );

    // 월별 신고: 반기 소계 없이 1~12월(7~18행), 총계 19행, 연말 대조 20~25행
    let mut monthly = ledger("full");
    monthly.semiannual = false;
    let month_bytes = payroll::workbook_bytes(&monthly).unwrap();
    assert!(part(&month_bytes, "xl/workbook.xml").contains(r#"name="월별""#));
    let h = cells(&half_bytes, SHEET);
    let m = cells(&month_bytes, SHEET);
    for c in ["B", "C", "E", "F", "G", "H", "I", "J", "K", "L", "M", "N", "Q", "R", "U", "V", "W", "X"] {
        for month in 1..=12 {
            let half_row = if month <= 6 { month + 6 } else { month + 7 };
            assert_eq!(value(&m, &format!("{c}{}", month + 6)), value(&h, &format!("{c}{half_row}")), "{c} {month}월");
        }
    }
    for c in ["B", "C", "D", "E", "F", "G", "H", "I", "J"] {
        for (month_row, half_row) in [(19, 21), (20, 22), (21, 23), (22, 24), (23, 25), (24, 26), (25, 27)] {
            assert_eq!(value(&m, &format!("{c}{month_row}")), value(&h, &format!("{c}{half_row}")), "{c}{half_row}");
        }
    }
    // 신고서(계산)는 매월 지급액 - 미제출비과세
    for row in 7..=18 {
        let n = |a: &str| value(&m, &format!("{a}{row}")).parse::<i64>().unwrap_or(0);
        assert_eq!(n("D"), n("C") - n("L"), "D{row}");
        assert_eq!(m[&format!("D{row}")].0, format!("C{row}-L{row}"));
    }
    assert_eq!(m["C19"].0, "SUM(C7:C18)");
    assert_eq!(value(&m, "A19"), "총계");
    assert_eq!(value(&m, "A20"), "계속제비");
    assert_eq!(value(&m, "A25"), "계");
    assert!(!m.contains_key("A26"));
    // 원본이 만들던 월별 시트(반기별 시트를 참조하던 표)와 값이 같다(D열 제외).
    let original = std::fs::read(fixtures().join("full/expected.xlsx")).unwrap();
    let o = cells(&original, "xl/worksheets/sheet2.xml");
    for (a, (_, v)) in &o {
        let row: usize = a.trim_start_matches(|ch: char| ch.is_alphabetic()).parse().unwrap();
        if (7..=19).contains(&row) && !a.starts_with('D') && !a.starts_with('A') && !v.is_empty() {
            assert_eq!(&value(&m, a), v, "{a}");
        }
    }
}

#[test]
fn print_on_one_or_two_landscape_pages() {
    // 급여만 있으면 A4 가로 한 페이지에 맞춘다.
    let only = payroll::workbook_bytes(&ledger("payroll_only")).unwrap();
    let text = part(&only, SHEET);
    assert!(text.contains(r#"<pageSetUpPr fitToPage="1" />"#));
    assert!(text.contains(r#"orientation="landscape" fitToWidth="1" fitToHeight="1""#));
    assert!(!text.contains("colBreaks"));
    assert!(!part(&only, "xl/workbook.xml").contains("Print_Titles"));

    // 다른 소득이 있으면 급여(A~L)와 그 밖(M~X) 두 페이지, A열 반복, 고정 배율
    for semiannual in [true, false] {
        let mut l = ledger("full");
        l.semiannual = semiannual;
        let full = payroll::workbook_bytes(&l).unwrap();
        let text = part(&full, SHEET);
        assert!(!text.contains("fitToPage"));
        assert!(text.contains(r#"<brk id="12" max="1048575" man="1" />"#));
        let scale: i64 = text.split(r#"scale=""#).nth(1).unwrap().split('"').next().unwrap().parse().unwrap();
        assert!((50..=100).contains(&scale), "배율 {scale}");
        let name = if semiannual { "반기별" } else { "월별" };
        assert!(part(&full, "xl/workbook.xml").contains(&format!(r#"localSheetId="0">'{name}'!$A:$A</definedName>"#)));
    }
}

#[test]
fn daily_rows_without_id_are_told_apart_by_name() {
    let mut sources: Vec<_> =
        inputs(&fixtures().join("full")).iter().map(|p| payroll::Sheet::read(p).unwrap()).collect();
    let with_id = payroll::Ledger::build(&sources).unwrap();
    // 주민등록번호를 비워 내려받은 일용직 자료
    let daily = sources.iter_mut().find(|s| s.kind == payroll::DAILY).unwrap();
    let id = daily.header(1, "주민등록번호");
    for (_, row) in daily.rows.iter_mut().filter(|(r, _)| **r > 2) {
        for cell in row.iter_mut().filter(|(c, _)| *c == id) {
            cell.1.clear();
        }
    }
    let without_id = payroll::Ledger::build(&sources).unwrap();
    for m in 1..=12 {
        assert_eq!(with_id.v[m][13..=16], without_id.v[m][13..=16], "{m}월");
    }
    assert!(without_id.notes.iter().any(|n| n.contains("식별번호가 없는 행은 성명으로 구분")));
}

fn sheet_of(kind: &'static str, header: &[&str], rows: &[&[&str]]) -> payroll::Sheet {
    let mut map = std::collections::BTreeMap::new();
    let row = |values: &[&str]| -> Vec<(u32, String)> {
        values.iter().enumerate().filter(|(_, v)| !v.is_empty()).map(|(i, v)| (i as u32 + 1, v.to_string())).collect()
    };
    map.insert(1, row(header));
    for (i, r) in rows.iter().enumerate() {
        map.insert(i as u32 + 2, row(r));
    }
    payroll::Sheet {
        path: format!("{kind}.xlsx").into(),
        kind,
        month: 0,
        payroll_year: 0,
        employer: String::new(),
        date1904: false,
        rows: map,
    }
}

fn exit_list(rows: &[&[&str]]) -> payroll::Sheet {
    sheet_of(payroll::EXITS, &["Code", "사원명", "완료"], rows)
}

fn retirement_list(rows: &[&[&str]]) -> payroll::Sheet {
    sheet_of(
        payroll::RETIREMENT,
        &["구분", "", "Code", "사원명", "지급년월", "퇴직금지급총액", "퇴직금", "소득세", "지방소득세"],
        rows,
    )
}

fn full_with(extra: Vec<payroll::Sheet>) -> payroll::Ledger {
    let mut sources: Vec<_> =
        inputs(&fixtures().join("full")).iter().map(|p| payroll::Sheet::read(p).unwrap()).collect();
    sources.extend(extra);
    payroll::Ledger::build(&sources).unwrap()
}

#[test]
fn exit_list_with_month_and_half_totals_and_retirement_pay() {
    // 가짜 자료의 추정 퇴사: 102 5월, 103 8월, 104 12월. 101은 12월까지 다니므로 목록과 다르다.
    let exits = exit_list(&[
        &["999", "없는사람", "완료/마감"],
        &["104", "가상사", "완료/마감"],
        &["101", "가상일", "완료/마감"],
        &["103", "가상삼", "완료/마감"],
        &["102", "가상이", "완료/마감"],
    ]);
    let retirement = retirement_list(&[
        &["근로", "퇴직", "102", "가상이", "2024-05", "1000000", "1000000", "10000", "1000"],
        &["근로", "퇴직", "104", "가상사", "2024-12", "2000000", "2000000", "20000", "2000"],
        &["근로", "퇴직", "101", "가상일", "2024-12", "500000", "500000", "0", "0"],
        &["근로", "퇴직", "888", "모르는사람", "2024-12", "300000", "300000", "0", "0"],
        &["", "순인원(총인원):4명(4명)", "", "", "", "3,800,000", "3,800,000", "30,000", "3,000"],
    ]);
    let l = full_with(vec![exits, retirement]);

    let bytes = payroll::workbook_bytes(&l).unwrap();
    let c = cells(&bytes, SHEET);
    // 27행(계) 다음 두 행을 비우고 30행 B열에 머리글, 31행부터 퇴사월(B, 그 달 첫 줄만)·성명(C)·
    // 퇴직금(E)·퇴직소득세(F)·퇴직지방소득세(G). 월계·반기 계는 C열 이름표와 D열 인원.
    assert_eq!(value(&c, "B30"), "퇴직소득");
    let row = |r: usize| -> Vec<String> {
        ["A", "B", "C", "D", "E", "F", "G"].iter().map(|a| value(&c, &format!("{a}{r}"))).collect()
    };
    let expect: [(usize, [&str; 7]); 8] = [
        (31, ["", "5", "가상이", "", "1000000", "10000", "1000"]),
        (32, ["", "", "계", "1", "1000000", "10000", "1000"]),
        (33, ["", "8", "가상삼", "", "", "", ""]),
        (34, ["", "12", "가상사", "", "2000000", "20000", "2000"]),
        (35, ["", "", "가상일", "", "500000", "0", "0"]),
        (36, ["", "", "월계", "2", "2500000", "20000", "2000"]),
        (37, ["", "", "계", "3", "2500000", "20000", "2000"]),
        (38, ["", "?", "없는사람", "", "", "", ""]),
    ];
    for (r, want) in expect {
        assert_eq!(row(r), want, "{r}행");
    }
    assert!(!c.contains_key("A29") && !c.contains_key("B29") && !c.contains_key("C39"));
    assert_eq!(c["E36"].0, "SUM(E34,E35)");
    assert_eq!(c["E37"].0, "SUM(E33,E34,E35)");
    let text = part(&bytes, SHEET);
    assert!(text.contains(r#"<dimension ref="A1:X38" />"#));
    // 금액 칸은 값이 없어도 회계 서식
    assert!(text.contains(r#"<c r="E33" s="4" />"#), "{}", &text[text.find(r#"r="E33""#).unwrap() - 5..][..60]);

    // 다르면 알린다: 목록에만 있는 사원, 급여대장에 없는 사원, 목록에 없는 퇴직소득
    let notes = l.review_notes([22, 23]).join("\n");
    assert!(notes.contains("101 가상일 · 중도퇴사자 목록에 있지만 급여대장으로는 퇴사로 보지 않아"), "{notes}");
    assert!(notes.contains("999 없는사람 · 중도퇴사자 목록에 있지만 급여대장에서 찾지 못했습니다"), "{notes}");
    assert!(notes.contains("888 모르는사람 · 퇴직소득 자료에 있지만 중도퇴사자 목록에 없어"), "{notes}");
    assert!(!notes.contains("목록에 없습니다."), "{notes}");

    // 월별 신고: 반기 계 없이 25행(계) 다음 두 행 비우고 28행 머리글, 29행부터
    let mut monthly = l.clone();
    monthly.semiannual = false;
    let c = cells(&payroll::workbook_bytes(&monthly).unwrap(), SHEET);
    assert_eq!(value(&c, "B28"), "퇴직소득");
    let lines: Vec<(String, String)> =
        (29..=34).map(|r| (value(&c, &format!("B{r}")), value(&c, &format!("C{r}")))).collect();
    let want = [("5", "가상이"), ("8", "가상삼"), ("12", "가상사"), ("", "가상일"), ("", "월계"), ("?", "없는사람")];
    assert_eq!(lines, want.map(|(a, b)| (a.to_string(), b.to_string())));
    assert_eq!(value(&c, "D33"), "2");
}

#[test]
fn inferred_exit_missing_from_list_is_reported() {
    // 104(12월 환급 퇴사)를 목록에서 빼면 알린다. 퇴직소득 자료가 없으면 금액은 빈칸이다.
    let l = full_with(vec![exit_list(&[&["102", "가상이", "완료/마감"], &["103", "가상삼", "완료/마감"]])]);
    let notes = l.review_notes([22, 23]).join("\n");
    assert!(
        notes.contains(
            "104 가상사 · 급여대장으로는 12월 퇴사로 보아 중도퇴사(G~J열)에 넣었지만 중도퇴사자 목록에 없습니다."
        ),
        "{notes}"
    );
    assert_eq!(notes.matches("중도퇴사자 목록").count(), 1, "{notes}");
    let c = cells(&payroll::workbook_bytes(&l).unwrap(), SHEET);
    let col = |a: &str| -> Vec<String> { (31..=34).map(|r| value(&c, &format!("{a}{r}"))).collect() };
    assert_eq!(col("B"), ["5", "", "8", ""]);
    assert_eq!(col("C"), ["가상이", "계", "가상삼", "계"]);
    assert_eq!(col("E"), ["", "", "", ""]);
}

#[test]
fn no_exit_list_means_no_exit_notes() {
    let notes = ledger("full").review_notes([22, 23]).join("\n");
    assert!(!notes.contains("중도퇴사자 목록"), "{notes}");
}

#[test]
fn zero_headcounts_show_dash_like_amounts() {
    // 인원수 열(B·G·M·Q·U)도 금액처럼 회계 서식(0은 -)이다. 값 0이 남아야 반기·총계 수식(COUNT=6)이 맞는다.
    let l = ledger("full");
    let bytes = payroll::workbook_bytes(&l).unwrap();
    let styles = part(&bytes, "xl/styles.xml");
    let xfs = &styles[styles.find("<cellXfs").unwrap()..];
    let fourth = xfs.match_indices("<xf ").nth(3).unwrap().0;
    assert!(xfs[fourth..].starts_with(r#"<xf numFmtId="41""#), "{}", &xfs[fourth..fourth + 80]);
    let sheet = part(&bytes, SHEET);
    for col in ["B", "G", "M", "Q", "U"] {
        for r in 7..=21 {
            let at = sheet.find(&format!(r#"<c r="{col}{r}""#)).unwrap_or_else(|| panic!("{col}{r}"));
            assert!(sheet[at..].split('>').next().unwrap().contains(r#"s="3""#), "{col}{r}");
        }
    }
}

/// 익월지급용 전년도 12월 급여대장(가짜: 2024년 12월 대장을 2023년 12월로)
fn prior_december() -> payroll::Sheet {
    let mut s = payroll::Sheet::read(&fixtures().join("full").join("가상상사-202412.xlsx")).unwrap();
    s.payroll_year = 2023;
    s
}

#[test]
fn deferred_pay_lays_out_salary_by_attribution_month() {
    let mut l = full_with(vec![prior_december()]);
    assert!(l.has_prior_december());
    // 당월지급이면 전년도 12월 대장은 쓰지 않는다.
    let plain = full_with(vec![]);
    assert_eq!(
        part(&payroll::workbook_bytes(&l).unwrap(), SHEET),
        part(&payroll::workbook_bytes(&plain).unwrap(), SHEET)
    );

    l.deferred = true;
    let bytes = payroll::workbook_bytes(&l).unwrap();
    let c = cells(&bytes, SHEET);
    // 급여(A~L): 4행 전년 12월, 7~11행 1~5월, 12행 계, 13~18행 6~11월, 19행 계, 20행 12월, 21행 총계
    assert_eq!(value(&c, "A4"), "12");
    assert_eq!(value(&c, "C4"), l.v[0][3].unwrap().to_string());
    assert_eq!(c["E4"].0, format!("IF(ISNUMBER(I4),{}-I4,\"\")", l.net[0][0].unwrap()));
    let a: Vec<String> = (7..=21).map(|r| value(&c, &format!("A{r}"))).collect();
    let want = ["1", "2", "3", "4", "5", "계", "6", "7", "8", "9", "10", "11", "계", "12", "총계"];
    assert_eq!(a, want);
    assert_eq!(value(&c, "C13"), l.v[6][3].unwrap().to_string());
    assert_eq!(value(&c, "C20"), l.v[12][3].unwrap().to_string());
    assert_eq!(c["C12"].0, "SUM(C7:C11)");
    assert_eq!(c["B19"].0, "IF(COUNT(B13:B18)=6,SUM(B13:B18),\"\")");
    assert_eq!(c["E12"].0, "IF(COUNT(E7:E11)=5,SUM(E7:E11),\"\")");
    assert_eq!(c["C21"].0, "IF(COUNT(C12,C19,C20)=3,SUM(C12,C19,C20),\"\")");
    // 4행(전년 12월)은 계·총계에 넣지 않는다.
    assert_eq!(value(&c, "C21"), l.annual(3).to_string());
    // 신고서(D): 계(1~5월)·계(6~11월)·12월에 C−L. 6월 행(13)은 비운다.
    assert_eq!(c["D12"].0, "C12-L12");
    assert_eq!(c["D19"].0, "C19-L19");
    assert_eq!(c["D20"].0, "C20-L20");
    assert_eq!(value(&c, "D13"), "");
    let reported = l.annual(3) - l.annual(12);
    assert_eq!(value(&c, "D21"), reported.to_string());

    // 일용직·사업·기타소득은 지급월 1~6월·7~12월 그대로 N~Y열로 밀리고, 앞의 M열에 월 이름
    let m: Vec<String> = (7..=21).map(|r| value(&c, &format!("M{r}"))).collect();
    let want = ["1", "2", "3", "4", "5", "6", "계", "7", "8", "9", "10", "11", "12", "계", "총계"];
    assert_eq!(m, want);
    assert_eq!(value(&c, "M5"), "월");
    assert_eq!(value(&c, "N5"), "일용직");
    assert_eq!(value(&c, "V5"), "기타소득");
    assert_eq!(value(&c, "N7"), l.v[1][13].unwrap().to_string());
    assert_eq!(value(&c, "N12"), l.v[6][13].unwrap().to_string());
    assert_eq!(c["N13"].0, "IF(COUNT(N7:N12)=6,SUM(N7:N12),\"\")");
    assert_eq!(c["Y21"].0, "IF(COUNT(Y13,Y20)=2,SUM(Y13,Y20),\"\")");
    let sheet = part(&bytes, SHEET);
    assert!(sheet.contains(r#"<mergeCell ref="M5:M6" />"#));
    assert!(sheet.contains(r#"<mergeCell ref="N5:O5" />"#));
    assert!(sheet.contains(r#"<dimension ref="A1:Y27" />"#));
    assert!(sheet.contains(r#"<brk id="12""#));
    // 두 번째 쪽은 M열이 월을 보여 주므로 A열을 되풀이하지 않는다.
    assert!(!part(&bytes, "xl/workbook.xml").contains("Print_Titles"));
    let guide = payroll::guide_lines(&l);
    assert!(guide.iter().any(|(k, v)| k == "지급 시기" && v.contains("4행 전년도 12월")), "{guide:?}");
    assert!(guide.iter().any(|(k, v)| k == "입력 내역" && v.contains("+ 2023년 12월")), "{guide:?}");
}

#[test]
fn deferred_pay_needs_prior_december_and_semiannual_filing() {
    let mut l = full_with(vec![]);
    l.deferred = true;
    let err = payroll::workbook_bytes(&l).unwrap_err();
    assert!(err.contains("전년도 12월 급여대장(가상상사-202312.xlsx)"), "{err}");
    let mut l = full_with(vec![prior_december()]);
    l.deferred = true;
    l.semiannual = false;
    assert_eq!(payroll::workbook_bytes(&l).unwrap_err(), "익월지급은 반기 신고에서만 집계합니다.");
}

/// 귀속년월과 지급일이 다른 건이 있는 가짜 사업소득(1월~다음 해 1월 지급분: 전년 12월 귀속 1월 지급,
/// 5월 귀속 6월 지급, 6월 귀속 6월 지급, 11월 귀속 12월 지급, 12월 귀속 다음 해 1월 지급, 다음 해 1월 귀속·지급)
fn deferred_business() -> payroll::Sheet {
    let row = |name: &'static str,
               id: &'static str,
               attributed: &'static str,
               paid: &'static str,
               amount: &'static str,
               tax: &'static str,
               local: &'static str|
     -> Vec<&'static str> {
        vec![name, "내", id, "[940600]자문/고문", attributed, paid, amount, "3.000%", "0", tax, local]
    };
    let rows = [
        row("가상갑", "800101-1******", "2023-12", "2024-01-10", "1000000", "30000", "3000"),
        row("가상을", "810101-2******", "2024-05", "2024-06-10", "2000000", "60000", "6000"),
        row("가상갑", "800101-1******", "2024-06", "2024-06-30", "500000", "15000", "1500"),
        row("가상병", "820101-1******", "2024-11", "2024-12-10", "700000", "21000", "2100"),
        row("가상병", "820101-1******", "2024-12", "2025-01-10", "800000", "24000", "2400"),
        row("가상정", "830101-1******", "2025-01", "2025-01-20", "300000", "9000", "900"),
        vec!["", "", "연간소득계", "(소득자: 5명  건수: 6)", "", "", "5,300,000", "", "", "159,000", "15,900"],
    ];
    let rows: Vec<&[&str]> = rows.iter().map(|r| r.as_slice()).collect();
    sheet_of(
        payroll::BUSINESS,
        &[
            "소득자명",
            "주민(외국인)등록번호",
            "",
            "소득구분",
            "귀속년월",
            "지급년월일",
            "지급액",
            "세율(%)",
            "학자금상환액",
            "소득세",
            "지방소득세",
        ],
        &rows,
    )
}

/// `full` 원천에서 `prefix`로 시작하는 파일을 `replacement`로 바꾼 원천
fn full_replacing(prefix: &str, replacement: payroll::Sheet) -> Vec<payroll::Sheet> {
    let mut sources: Vec<_> = inputs(&fixtures().join("full"))
        .iter()
        .filter(|p| !p.file_name().unwrap().to_string_lossy().starts_with(prefix))
        .map(|p| payroll::Sheet::read(p).unwrap())
        .collect();
    sources.push(replacement);
    sources
}

#[test]
fn business_income_paid_later_is_counted_in_its_attribution_month() {
    let sources = full_replacing("사업소득", deferred_business());
    let mut l = payroll::Ledger::build(&sources).unwrap();
    // 표의 값은 귀속월 기준이다. 전년도 귀속분(2023-12 귀속·1월 지급)과 다음 해 귀속분은 이 해 표에 넣지 않고,
    // 12월 귀속·다음 해 1월 지급분은 12월에 넣는다.
    let amount = |m: usize| l.v[m][18].unwrap();
    assert_eq!((amount(1), amount(5), amount(6), amount(11), amount(12)), (0, 2_000_000, 500_000, 700_000, 800_000));
    assert_eq!(l.annual(18), 4_000_000);
    let noted = |l: &payroll::Ledger, text: &str| l.notes.iter().any(|n| n.contains(text));
    assert!(noted(&l, "귀속년월과 지급월이 다른 건이 4건"), "{:?}", l.notes);
    assert!(noted(&l, "귀속년월이 2023년 이전인 1건(1,000,000원)"), "{:?}", l.notes);
    assert!(noted(&l, "귀속년월이 2025년인 다음 해 1월 지급분 1건은"), "{:?}", l.notes);

    // 반기 신고: 양식 배치 그대로(7~12행 1~6월, 13행 계, 14~19행 7~12월, 20행 계, 21행 총계), 월 열 없음
    let bytes = payroll::workbook_bytes(&l).unwrap();
    let c = cells(&bytes, SHEET);
    assert_eq!(value(&c, "Q5"), "사업소득");
    assert_eq!((value(&c, "R11"), value(&c, "R12"), value(&c, "R18"), value(&c, "R19")),
        ("2000000".into(), "500000".into(), "700000".into(), "800000".into()));
    assert_eq!(c["R13"].0, "IF(COUNT(R7:R12)=6,SUM(R7:R12),\"\")");
    assert_eq!(value(&c, "R21"), "4000000");
    assert!(!part(&bytes, SHEET).contains(r#"<c r="R4""#), "4행은 익월지급 급여에만 쓴다");
    // 원천징수이행상황신고서(지급 기준)에 옮길 값이 표와 다른 반기를 작성 안내에 적는다.
    let guide = payroll::guide_lines(&l);
    let report = |guide: &[(String, String)], head: &str| {
        guide.iter().find(|(k, v)| k == payroll::CHECK_KEY && v.starts_with(head)).map(|(_, v)| v.clone())
    };
    let first = report(&guide, "상반기 원천징수이행상황신고서").expect("상반기: 지급 3,500,000 · 귀속 2,500,000");
    assert!(first.contains("사업소득 3명, 지급액 3,500,000원, 소득세 105,000원, 지방소득세 10,500원"), "{first}");
    assert!(first.contains("13행"), "{first}");
    let second = report(&guide, "하반기 원천징수이행상황신고서").expect("하반기: 지급 700,000 · 귀속 1,500,000");
    assert!(second.contains("지급액 700,000원"), "{second}");

    // 월별 신고도 귀속월 기준(7~18행 1~12월, 19행 총계). 신고서 값은 지급월 값이 표와 다른 달만 적는다.
    l.semiannual = false;
    let c = cells(&payroll::workbook_bytes(&l).unwrap(), SHEET);
    assert_eq!((value(&c, "R7"), value(&c, "R11"), value(&c, "R18")), ("0".into(), "2000000".into(), "800000".into()));
    assert_eq!(value(&c, "R19"), "4000000");
    let guide = payroll::guide_lines(&l);
    let june = report(&guide, "6월 원천징수이행상황신고서").expect("6월은 지급 2,500,000 · 귀속 500,000");
    assert!(june.contains("사업소득 2명, 지급액 2,500,000원, 소득세 75,000원, 지방소득세 7,500원"), "{june}");
    assert!(june.contains("12행"), "{june}");
    for m in [1, 5, 11, 12] {
        assert!(report(&guide, &format!("{m}월 원천징수이행상황신고서")).is_some(), "{m}월: {guide:?}");
    }
    for m in [2, 3, 4, 7] {
        assert!(report(&guide, &format!("{m}월 원천징수이행상황신고서")).is_none(), "{m}월: {guide:?}");
    }

    // 다음 해 2월 이후 지급분은 받지 않는다.
    let mut late = deferred_business();
    late.rows.insert(
        10,
        vec![
            (1, "가상무".into()),
            (3, "840101-1******".into()),
            (5, "2024-12".into()),
            (6, "2025-02-10".into()),
            (7, "100".into()),
        ],
    );
    let err = payroll::Ledger::build(&full_replacing("사업소득", late)).unwrap_err();
    assert!(err.contains("지급연도가 섞여 있습니다"), "{err}");
}

#[test]
fn daily_wages_are_counted_in_the_work_month() {
    let path = fixtures().join("full").join("일용직급여.xlsx");
    let base = payroll::Ledger::build(&full_replacing("일용직", payroll::Sheet::read(&path).unwrap())).unwrap();
    let mut daily = payroll::Sheet::read(&path).unwrap();
    let work = daily.need(2, "근무월").unwrap();
    let gross = daily.need(1, "총지급액(과세소득)").unwrap();
    let amount = |s: &payroll::Sheet, row: u32| s.at(row, gross).replace(',', "").parse::<i64>().unwrap();
    // 3행: 1월 지급·전년도 12월 근무(이 해 표에서 뺀다), 13행: 4월 지급·3월 근무(3월에 넣는다)
    let (prior, moved) = (amount(&daily, 3), amount(&daily, 13));
    set_cell(&mut daily, 3, work, "12");
    set_cell(&mut daily, 13, work, "03");
    let l = payroll::Ledger::build(&full_replacing("일용직", daily)).unwrap();
    let wages = |l: &payroll::Ledger, m: usize| l.v[m][14].unwrap();
    assert_eq!(wages(&l, 1), wages(&base, 1) - prior);
    assert_eq!(wages(&l, 3), wages(&base, 3) + moved);
    assert_eq!(wages(&l, 4), wages(&base, 4) - moved);
    assert!(l.notes.iter().any(|n| n.contains("일용직") && n.contains("전년도 근무분 1건")), "{:?}", l.notes);
    let guide = payroll::guide_lines(&l);
    assert!(
        guide.iter().any(|(k, v)| k == payroll::CHECK_KEY && v.starts_with("상반기 원천징수이행상황신고서") && v.contains("일용직")),
        "{guide:?}"
    );
}

/// 표의 한 칸을 바꾼다(가짜 자료 변형용).
fn set_cell(s: &mut payroll::Sheet, row: u32, col: u32, value: &str) {
    let cells = s.rows.get_mut(&row).unwrap();
    match cells.iter_mut().find(|(c, _)| *c == col) {
        Some((_, v)) => *v = value.into(),
        None => cells.push((col, value.into())),
    }
}

#[test]
fn prior_december_leavers_are_noted_only_for_deferred_pay() {
    // 2024년 12월 대장의 환급자 104를 올해 대장에 없는 사원(199)으로 바꿔 전년 12월 퇴사자로 만든다.
    let mut prior = prior_december();
    let code = prior.need(1, "사원코드").unwrap();
    set_cell(&mut prior, 4, code, "199");
    let mut l = full_with(vec![prior]);
    assert_eq!(l.v[0][7], Some(1));
    let noted = |l: &payroll::Ledger| {
        payroll::guide_lines(l).iter().any(|(k, v)| k == payroll::CHECK_KEY && v.contains("4행 중도퇴사"))
    };
    // 당월지급 결과에는 4행이 없으니 알리지 않는다.
    assert!(!noted(&l));
    l.deferred = true;
    assert!(noted(&l));
}

#[test]
fn same_month_note_appears_once_for_several_employees() {
    // 2월에 106에 더해 105도 환급 후 계속 다니게 한다(합계 행도 맞춘다).
    let mut sources: Vec<_> =
        inputs(&fixtures().join("full")).iter().map(|p| payroll::Sheet::read(p).unwrap()).collect();
    let feb = sources.iter_mut().find(|s| s.kind == payroll::MONTHLY && s.month == 2).unwrap();
    let tax = feb.need(2, "소득세").unwrap();
    set_cell(feb, 6, tax, "-45000");
    set_cell(feb, 8, tax, "95,000");
    let l = payroll::Ledger::build(&sources).unwrap();
    let notes = l.notes.iter().filter(|n| n.starts_with("2월 환급 후 이후 대장")).count();
    assert_eq!(notes, 1, "{:?}", l.notes);
}

#[test]
fn employee_notes_point_at_year_end_rows_of_the_chosen_sheet() {
    let mut l = ledger("full");
    let note = |l: &payroll::Ledger| {
        payroll::guide_lines(l).into_iter().find(|(k, v)| k == payroll::REVIEW_KEY && v.starts_with("104 ")).unwrap().1
    };
    assert!(note(&l).contains("H22·H23"), "{}", note(&l));
    // 월별 시트는 반기 소계 두 줄이 없어 연말 대조가 20·21행이다.
    l.semiannual = false;
    assert!(note(&l).contains("H20·H21"), "{}", note(&l));
}
