//! 급여·소득 집계 화면. 원천 파일 선택, 급여 미리보기와 실물 대조 안내, 저장.
//!
//! 신고서·연말 조정 칸(D1, H23~H25, I23·J23)은 결과 엑셀에서 사람이 채우므로 앱에서 받지 않는다.

// 월 번호(1~12)를 원본과 같은 첨자로 쓴다.
#![allow(clippy::needless_range_loop)]

use std::collections::BTreeMap;
use std::path::{Path, PathBuf};

use eframe::egui::{self, Color32, RichText};
use payroll::{LABELS, Ledger, Sheet, num_opt};

use crate::employer_names::EmployerNames;
use crate::{paths, style};

/// 결과 엑셀 작성 안내의 (구분, 내용) 줄
type GuideLines = Vec<(String, String)>;

/// 미리보기에 보이는 급여 열(결과 양식의 열 번호). 사람이 판단할 부분은 급여뿐이고,
/// 일용직·사업소득·기타소득은 원천 자료 그대로 결과 엑셀에 들어가므로 화면에 표로 띄우지 않는다.
const PREVIEW_COLS: [usize; 10] = [2, 3, 5, 6, 7, 8, 9, 10, 11, 12];

#[derive(Clone, Copy, PartialEq, Eq)]
enum View {
    Sources,
    Summary,
}

pub struct PayrollTab {
    files: BTreeMap<String, Sheet>,
    ledger: Option<Ledger>,
    view: View,
    status: String,
    /// 신고 주기: 반기면 true(반기별 집계), 월별이면 false(월별 집계)
    semiannual: bool,
    /// 급여 지급 시기: 익월지급(귀속월 다음 달 지급)이면 true. 반기 신고에서만 고를 수 있다.
    deferred: bool,
    /// 결과 엑셀 A1과 파일 이름에 쓸 업체명. 처음엔 기억한 이름 또는 파일명의 사업장명.
    employer: String,
    /// 업체명을 채운 급여대장 파일명의 사업장명(다른 업체 자료가 들어오면 다시 채운다)
    employer_source: Option<String>,
    employers: EmployerNames,
    /// 요약 화면에 보일 결과 엑셀 작성 안내의 줄(확인 사항·확인할 사원). 신고 주기·지급 시기를 바꾸면 다시 만든다.
    guide: Option<((bool, bool), GuideLines)>,
}

impl Default for PayrollTab {
    fn default() -> Self {
        Self {
            files: BTreeMap::new(),
            ledger: None,
            view: View::Sources,
            status: "같은 사업장·연도의 월별 급여대장 12개를 선택하세요. 일용직·사업소득·기타소득·중도퇴사자·퇴직소득은 자료가 있는 것만 추가합니다."
                .into(),
            semiannual: true,
            deferred: false,
            employer: String::new(),
            employer_source: None,
            employers: EmployerNames::new(paths::payroll_employers_file()),
            guide: None,
        }
    }
}

fn alert(text: &str) {
    rfd::MessageDialog::new().set_title("파일 확인").set_description(text).set_level(rfd::MessageLevel::Warning).show();
}

fn file_name(p: &Path) -> String {
    p.file_name().map(|n| n.to_string_lossy().into_owned()).unwrap_or_default()
}

fn records(has: bool, n: i64) -> String {
    if has { format!("{n}건") } else { "미입력".into() }
}

impl PayrollTab {
    /// 전년도 12월(익월지급용)을 뺀 월별 급여대장 수
    fn monthly_count(files: &BTreeMap<String, Sheet>) -> usize {
        Self::current_months(files.values()).len()
    }

    /// 가장 최근 연도의 바로 앞 연도 12월 급여대장이면 익월지급용 전년도 12월로 본다.
    fn is_prior_december<'a>(all: impl Iterator<Item = &'a Sheet> + Clone, s: &Sheet) -> bool {
        let year = all.filter(|x| x.kind == payroll::MONTHLY).map(|x| x.payroll_year).max().unwrap_or(0);
        s.kind == payroll::MONTHLY && s.payroll_year == year - 1 && s.month == 12
    }

    fn current_months<'a>(all: impl Iterator<Item = &'a Sheet> + Clone) -> Vec<&'a Sheet> {
        all.clone().filter(|s| s.kind == payroll::MONTHLY && !Self::is_prior_december(all.clone(), s)).collect()
    }

    fn has_prior_december(files: &BTreeMap<String, Sheet>) -> bool {
        files.values().any(|s| Self::is_prior_december(files.values(), s))
    }

    /// 새로 고른 파일을 지금 자료에 넣는다. 12개월을 한꺼번에 고르면 새로 시작하되, 먼저 넣은
    /// 같은 업체의 바로 앞 연도 12월 급여대장(익월지급용)은 남긴다.
    fn merge(files: &BTreeMap<String, Sheet>, list: Vec<Sheet>) -> BTreeMap<String, Sheet> {
        let batch = Self::current_months(list.iter());
        let mut next = if batch.len() == 12 && Self::monthly_count(files) > 0 {
            let prior = |s: &&Sheet| {
                s.kind == payroll::MONTHLY
                    && s.month == 12
                    && s.payroll_year == batch[0].payroll_year - 1
                    && s.employer == batch[0].employer
            };
            files.values().filter(prior).map(|s| (s.slot(), s.clone())).collect()
        } else {
            files.clone()
        };
        for s in list {
            next.insert(s.slot(), s);
        }
        next
    }

    /// 원본 `Import`: 파일을 읽어 자리(월·유형)에 넣고, 12개월이 모이면 집계한다.
    pub fn import(&mut self, paths: Vec<PathBuf>, expected: Option<&str>) {
        if paths.is_empty() {
            return;
        }
        let list = match paths.iter().map(|p| Sheet::read(p)).collect::<Result<Vec<_>, _>>() {
            Ok(l) => l,
            Err(e) => return alert(&e),
        };
        if let Some(kind) = expected
            && list.iter().any(|s| s.kind != kind)
        {
            return alert(&format!("{kind} 원천 파일을 선택하세요."));
        }
        let mut slots: Vec<String> = list.iter().map(Sheet::slot).collect();
        slots.sort();
        slots.dedup();
        if slots.len() != list.len() {
            return alert("같은 월의 급여대장 또는 같은 유형의 집계 파일을 중복 선택했습니다.");
        }
        let next = Self::merge(&self.files, list);
        let result = if Self::monthly_count(&next) == 12 {
            let sources: Vec<Sheet> = next.values().cloned().collect();
            match Ledger::build(&sources) {
                Ok(l) => Some(l),
                Err(e) => return alert(&e),
            }
        } else {
            None
        };
        self.files = next;
        self.ledger = result;
        self.fill_employer();
        self.update_status();
        if self.ledger.is_some() {
            self.view = View::Summary;
        }
    }

    /// 상태 줄: 넣은 파일과 집계 결과에서 만든다(파일을 넣거나 뺄 때마다).
    fn update_status(&mut self) {
        self.guide = None;
        let Some(l) = &self.ledger else {
            self.status = format!("{}개 선택됨. 남은 월별 급여대장을 추가하세요.", self.files.len());
            return;
        };
        let prior = if l.has_prior_december() { " + 전년도 12월" } else { "" };
        self.status = format!(
            "급여대장 12개월{prior} · 일용직 {} · 사업소득 {} · 기타소득 {} · 중도퇴사자 {} · 퇴직소득 {}   |   결과 엑셀을 저장할 수 있습니다.",
            records(l.has_daily, l.day_records),
            records(l.has_business, l.biz_records),
            records(l.has_other, l.other_records),
            if l.exits_given { format!("{}명", l.exits.len()) } else { "미입력".to_string() },
            if self.files.contains_key(payroll::RETIREMENT) {
                format!("{}명", l.exits.iter().filter(|x| x.retirement.is_some()).count())
            } else {
                "미입력".to_string()
            }
        );
    }

    /// 다른 업체(파일명의 사업장명)의 급여대장이 들어오면 업체명 칸을 그 업체의 이름으로 채운다.
    fn fill_employer(&mut self) {
        let Some(l) = &self.ledger else { return };
        if self.employer_source.as_deref() != Some(l.employer.as_str()) {
            // 파일을 넣기 전에 직접 적은 이름은 그대로 둔다.
            if self.employer_source.is_some() || self.employer.trim().is_empty() {
                self.employer = self.employers.get(&l.employer);
            }
            self.employer_source = Some(l.employer.clone());
        }
    }

    /// 선택 사항인 자료(일용직·사업소득 등 유형, 또는 전년도 12월 급여대장의 자리)를 뺀다.
    fn remove(&mut self, slot: &str) {
        let mut next = self.files.clone();
        next.remove(slot);
        self.ledger = if Self::monthly_count(&next) == 12 {
            let sources: Vec<Sheet> = next.values().cloned().collect();
            match Ledger::build(&sources) {
                Ok(l) => Some(l),
                Err(e) => return alert(&e),
            }
        } else {
            None
        };
        self.files = next;
        self.update_status();
    }

    fn pick(&mut self, expected: Option<&str>) {
        let title = match expected {
            None => "원천 엑셀 선택".to_string(),
            Some(k) => format!("{k} 엑셀 선택"),
        };
        let dialog = rfd::FileDialog::new().set_title(&title).add_filter("Excel 통합 문서", &["xlsx"]);
        let paths = if expected.is_none() || expected == Some(payroll::MONTHLY) {
            dialog.pick_files().unwrap_or_default()
        } else {
            dialog.pick_file().into_iter().collect()
        };
        self.import(paths, expected);
    }

    /// 고른 신고 주기·지급 시기를 넣은 장부
    fn configured(&self, ledger: &Ledger) -> Ledger {
        let mut ledger = ledger.clone();
        ledger.semiannual = self.semiannual;
        ledger.deferred = self.semiannual && self.deferred;
        ledger
    }

    fn save(&mut self) {
        let Some(ledger) = &self.ledger else { return };
        let mut ledger = self.configured(ledger);
        if ledger.deferred && !ledger.has_prior_december() {
            return alert(&payroll::prior_december_missing(&ledger));
        }
        let employer = self.employer.trim();
        // 업체명을 기억하지 못해도 결과 저장은 계속한다(저장 뒤 상태 줄에 알린다).
        let remembered = if !ledger.employer.is_empty() && !employer.is_empty() {
            self.employers.save(&ledger.employer, employer).err()
        } else {
            None
        };
        if !employer.is_empty() {
            ledger.employer = employer.to_string();
        }
        let ledger = &ledger;
        let year = ledger.year;
        let name = if ledger.employer.is_empty() {
            format!("최종결과물_{year}.xlsx")
        } else {
            format!("{}_최종결과물_{year}.xlsx", paths::file_name_part(&ledger.employer))
        };
        let mut dialog = rfd::FileDialog::new()
            .set_title("결과 엑셀 저장")
            .add_filter("Excel 통합 문서", &["xlsx"])
            .set_file_name(name);
        if let Some(dir) = self.files.values().next().and_then(|s| s.path.parent()) {
            dialog = dialog.set_directory(dir);
        }
        let Some(mut path) = dialog.save_file() else { return };
        if path.extension().is_none() {
            path.set_extension("xlsx");
        }
        let sources: Vec<Sheet> = self.files.values().cloned().collect();
        match payroll::save(&path, ledger, &sources, true) {
            Ok(()) => {
                self.status = match remembered {
                    None => format!("저장 완료 · {}", file_name(&path)),
                    Some(e) => format!("저장 완료 · {} · 업체명은 기억하지 못했습니다: {e}", file_name(&path)),
                };
                rfd::MessageDialog::new()
                    .set_title("급여·소득 집계")
                    .set_description(format!(
                        "결과를 저장했습니다.\n{}\n\n원천에 없는 항목은 ‘작성 안내’에서 확인하세요.",
                        path.display()
                    ))
                    .set_level(rfd::MessageLevel::Info)
                    .show();
            }
            Err(e) => alert(&e),
        }
    }

    pub fn ui(&mut self, ui: &mut egui::Ui) {
        let ctx = ui.ctx().clone();
        let dropped: Vec<PathBuf> = ctx.input(|i| i.raw.dropped_files.iter().map(|f| f.path().to_path_buf()).collect());
        if !dropped.is_empty() {
            self.import(dropped, None);
        }
        let hovering = ctx.input(|i| !i.raw.hovered_files.is_empty());

        ui.add_space(6.0);
        ui.label(RichText::new(&self.status).color(style::MUTED));
        ui.add_space(4.0);
        ui.horizontal(|ui| {
            ui.selectable_value(&mut self.view, View::Sources, RichText::new("원천 파일").strong());
            let summary = ui.add_enabled(
                self.ledger.is_some(),
                egui::Button::selectable(self.view == View::Summary, RichText::new("월별 집계").strong()),
            );
            if summary.clicked() {
                self.view = View::Summary;
            }
            ui.with_layout(egui::Layout::right_to_left(egui::Align::Center), |ui| {
                let ready = self.ledger.is_some();
                let save =
                    egui::Button::new(RichText::new("결과 엑셀 저장").strong().color(Color32::WHITE)).fill(style::TEAL);
                if ui.add_enabled(ready, save).clicked() {
                    self.save();
                }
            });
        });
        ui.separator();
        match self.view {
            View::Sources => self.sources_ui(ui, hovering),
            View::Summary => self.summary_ui(ui),
        }
    }

    fn sources_ui(&mut self, ui: &mut egui::Ui, hovering: bool) {
        let stroke = if hovering {
            egui::Stroke::new(2.0, style::TEAL)
        } else {
            egui::Stroke::new(1.0, Color32::from_gray(190))
        };
        egui::Frame::new()
            .fill(if hovering { Color32::from_rgb(228, 242, 240) } else { Color32::WHITE })
            .stroke(stroke)
            .corner_radius(8.0)
            .inner_margin(16.0)
            .show(ui, |ui| {
                ui.set_width(ui.available_width());
                ui.horizontal(|ui| {
                    ui.label(RichText::new("신고 주기").strong());
                    ui.add_space(8.0);
                    ui.radio_value(&mut self.semiannual, true, "반기");
                    ui.radio_value(&mut self.semiannual, false, "월별");
                    ui.add_space(8.0);
                    let hint = if self.semiannual {
                        "결과 엑셀에 반기별 시트(상·하반기 소계 포함)를 만듭니다."
                    } else {
                        "결과 엑셀에 월별 시트(1~12월, 반기 소계 없음)를 만듭니다."
                    };
                    ui.label(RichText::new(hint).small().color(style::MUTED));
                });
                if !self.semiannual {
                    self.deferred = false;
                }
                ui.add_space(6.0);
                ui.horizontal(|ui| {
                    ui.label(RichText::new("급여 지급").strong());
                    ui.add_space(8.0);
                    ui.radio_value(&mut self.deferred, false, "당월지급");
                    ui.add_enabled_ui(self.semiannual, |ui| {
                        ui.radio_value(&mut self.deferred, true, "익월지급")
                            .on_disabled_hover_text("익월지급은 반기 신고에서만 집계합니다.");
                    });
                    ui.add_space(8.0);
                    let hint = if self.deferred {
                        "귀속월 다음 달 지급. 전년도 12월 급여대장도 함께 넣습니다. 급여는 귀속월 기준(전년12월 / 1~5월 / 계 / 6~11월 / 계 / 12월 / 총계)."
                    } else {
                        "1월분 급여를 1월에 지급하는 경우(귀속월 = 지급월)."
                    };
                    ui.label(RichText::new(hint).small().color(style::MUTED));
                });
                if self.deferred
                    && let Some(l) = &self.ledger
                    && !l.has_prior_december()
                {
                    ui.label(
                        RichText::new(format!("⚠ {}", payroll::prior_december_missing(l))).color(Color32::from_rgb(190, 60, 40)),
                    );
                }
                ui.add_space(6.0);
                ui.horizontal(|ui| {
                    ui.label(RichText::new("업체명").strong());
                    ui.add_space(22.0);
                    ui.add(
                        egui::TextEdit::singleline(&mut self.employer)
                            .desired_width(220.0)
                            .hint_text("급여대장 파일명의 사업장명"),
                    );
                    ui.add_space(8.0);
                    ui.label(
                        RichText::new("결과 엑셀 A1과 파일 이름에 씁니다. 고친 이름은 다음에도 기억합니다.")
                            .small()
                            .color(style::MUTED),
                    );
                });
                ui.add_space(8.0);
                let pick_all = egui::Button::new(RichText::new("엑셀 파일 선택").strong().color(Color32::WHITE)).fill(style::TEAL);
                if ui.add(pick_all).clicked() {
                    self.pick(None);
                }
                ui.label(RichText::new("파일을 한꺼번에 끌어 놓거나 유형별로 나누어 선택하세요.").small().color(style::MUTED));
                ui.add_space(8.0);
                let mut pick: Option<&'static str> = None;
                let mut remove: Option<String> = None;
                let prior_slot =
                    self.files.values().find(|s| Self::is_prior_december(self.files.values(), s)).map(Sheet::slot);
                egui::Grid::new("payroll-sources").num_columns(3).spacing([16.0, 10.0]).show(ui, |ui| {
                    for kind in payroll::TYPES {
                        ui.label(RichText::new(kind).strong());
                        let group: Vec<&Sheet> = self.files.values().filter(|s| s.kind == kind).collect();
                        let text = if group.is_empty() {
                            RichText::new("선택 전").color(style::MUTED)
                        } else if kind == payroll::MONTHLY {
                            let current = Self::current_months(group.iter().copied());
                            let mut months: Vec<u32> = current.iter().map(|s| s.month).collect();
                            months.sort_unstable();
                            let list = months.iter().map(|m| format!("{m}월")).collect::<Vec<_>>().join(", ");
                            let prior = if Self::has_prior_december(&self.files) { " + 전년도 12월" } else { "" };
                            RichText::new(format!("{} / 12개월{prior}   ·   {list}", current.len())).color(style::INK)
                        } else {
                            RichText::new(file_name(&group[0].path)).color(style::INK)
                        };
                        let has = !group.is_empty();
                        ui.allocate_ui_with_layout(
                            egui::vec2(520.0, 20.0),
                            egui::Layout::left_to_right(egui::Align::Center),
                            |ui| {
                                ui.set_min_width(520.0);
                                ui.add(egui::Label::new(text).truncate());
                            },
                        );
                        ui.horizontal(|ui| {
                            if ui.button("선택").clicked() {
                                pick = Some(kind);
                            }
                            if kind != payroll::MONTHLY && has && ui.button("빼기").clicked() {
                                remove = Some(kind.to_string());
                            }
                            if kind == payroll::MONTHLY
                                && let Some(slot) = &prior_slot
                                && ui.button("전년도 12월 빼기").clicked()
                            {
                                remove = Some(slot.clone());
                            }
                        });
                        ui.end_row();
                    }
                });
                if let Some(kind) = pick {
                    self.pick(Some(kind));
                } else if let Some(slot) = remove {
                    self.remove(&slot);
                }
                ui.add_space(8.0);
                ui.label(
                    RichText::new("급여대장의 월은 파일명 끝의 연월(사업장명-YYYYMM.xlsx)로 구분합니다. 다른 자료는 유형별로 한 개씩 추가할 수 있습니다. 퇴직소득은 중도퇴사자 목록과 함께 넣으면 퇴사자 줄에 들어갑니다.")
                        .small()
                        .color(style::MUTED),
                );
            });
    }

    fn summary_ui(&mut self, ui: &mut egui::Ui) {
        let Some(ledger) = &self.ledger else { return };
        let key = (self.semiannual, self.deferred);
        if self.guide.as_ref().is_none_or(|(k, _)| *k != key) {
            self.guide = Some((key, payroll::guide_lines(&self.configured(ledger))));
        }
        let guide = self.guide.as_ref().map(|(_, g)| g.as_slice()).unwrap_or_default();
        let lines = |key: &str| guide.iter().filter(move |(k, _)| k == key).map(|(_, v)| v).collect::<Vec<_>>();
        let (checks, notes) = (lines(payroll::CHECK_KEY), lines(payroll::REVIEW_KEY));
        egui::ScrollArea::both().auto_shrink(false).show(ui, |ui| {
            egui::Grid::new("payroll-summary").striped(true).min_col_width(64.0).spacing([14.0, 6.0]).show(ui, |ui| {
                ui.label(RichText::new("월").strong());
                for c in PREVIEW_COLS {
                    ui.label(RichText::new(LABELS[c - 1]).strong().small());
                }
                ui.end_row();
                for m in 1..=12 {
                    ui.label(format!("{m}월"));
                    for c in PREVIEW_COLS {
                        ui.with_layout(egui::Layout::right_to_left(egui::Align::Center), |ui| {
                            ui.label(num_opt(ledger.v[m][c]));
                        });
                    }
                    ui.end_row();
                }
            });
            ui.add_space(8.0);
            ui.label(
                RichText::new(format!(
                    "일용직 {} · 사업소득 {} · 기타소득 {}은(는) 원천 자료 그대로 결과 엑셀에 들어갑니다.",
                    records(ledger.has_daily, ledger.day_records),
                    records(ledger.has_business, ledger.biz_records),
                    records(ledger.has_other, ledger.other_records)
                ))
                .small()
                .color(style::MUTED),
            );
            ui.label(
                RichText::new("급여 인원은 지급액이 있는 사원만 세고, 중도퇴사는 마지막 등재월과 환급으로 추정합니다.")
                    .small()
                    .color(style::MUTED),
            );

            // 자료 확인 사항(결과 엑셀 '작성 안내'에도 같은 줄이 들어간다)
            let orange = Color32::from_rgb(196, 110, 0);
            if !checks.is_empty() {
                ui.add_space(12.0);
                ui.label(RichText::new(format!("자료 확인 사항 {}건", checks.len())).strong().color(orange));
                ui.label(
                    RichText::new("결과 엑셀의 ‘작성 안내’에도 같은 내용이 들어갑니다.").small().color(style::MUTED),
                );
                ui.add_space(4.0);
                for check in checks {
                    ui.label(RichText::new(format!("• {check}")).color(style::INK));
                }
            }

            // 급여대장 실물과 대조할 사원(결과 엑셀 '작성 안내'에도 같은 내용이 들어간다)
            ui.add_space(12.0);
            if notes.is_empty() {
                ui.label(RichText::new("급여대장만으로 판단하기 어려운 사원이 없습니다.").color(style::OK));
            } else {
                ui.label(RichText::new(format!("급여대장 실물과 대조할 사원 {}명", notes.len())).strong().color(orange));
                ui.label(
                    RichText::new("결과 엑셀의 ‘작성 안내’ 맨 아래에도 같은 내용이 들어갑니다. 실물과 다르면 해당 칸을 엑셀에서 고치세요.")
                        .small()
                        .color(style::MUTED),
                );
                ui.add_space(4.0);
                for note in notes {
                    ui.label(RichText::new(format!("• {note}")).color(style::INK));
                }
            }
        });
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn month(employer: &str, year: i32, month: u32) -> Sheet {
        Sheet {
            path: PathBuf::from(format!("{employer}-{year}{month:02}.xlsx")),
            kind: payroll::MONTHLY,
            month,
            payroll_year: year,
            employer: employer.into(),
            date1904: false,
            rows: BTreeMap::new(),
        }
    }

    fn year(employer: &str, y: i32) -> Vec<Sheet> {
        (1..=12).map(|m| month(employer, y, m)).collect()
    }

    fn slots(files: &BTreeMap<String, Sheet>) -> Vec<(i32, u32)> {
        files.values().map(|s| (s.payroll_year, s.month)).collect()
    }

    #[test]
    fn prior_december_added_first_survives_the_twelve_months() {
        let files = PayrollTab::merge(&BTreeMap::new(), vec![month("가나", 2023, 12)]);
        let files = PayrollTab::merge(&files, year("가나", 2024));
        assert_eq!(files.len(), 13);
        assert!(PayrollTab::has_prior_december(&files));
    }

    #[test]
    fn reloading_the_twelve_months_keeps_the_prior_december() {
        let mut first = year("가나", 2024);
        first.push(month("가나", 2023, 12));
        let files = PayrollTab::merge(&BTreeMap::new(), first);
        let files = PayrollTab::merge(&files, year("가나", 2024));
        assert_eq!(files.len(), 13);
        assert!(PayrollTab::has_prior_december(&files));
    }

    #[test]
    fn other_employer_or_distant_year_starts_fresh() {
        let mut first = year("가나", 2024);
        first.push(month("가나", 2023, 12));
        let base = PayrollTab::merge(&BTreeMap::new(), first);
        // 다음 해로 넘어가면 같은 업체의 그해 12월이 새 연도의 전년도 12월로 남는다.
        let next_year = PayrollTab::merge(&base, year("가나", 2025));
        let expected: Vec<_> = std::iter::once((2024, 12)).chain((1..=12).map(|m| (2025, m))).collect();
        assert_eq!(slots(&next_year), expected);
        let two_years_later = PayrollTab::merge(&base, year("가나", 2026));
        assert_eq!(slots(&two_years_later), (1..=12).map(|m| (2026, m)).collect::<Vec<_>>());
        let other_employer = PayrollTab::merge(&base, year("다라", 2024));
        assert_eq!(slots(&other_employer), (1..=12).map(|m| (2024, m)).collect::<Vec<_>>());
    }
}
