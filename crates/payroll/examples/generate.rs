//! 원본 `Payroll.exe --generate`와 같은 명령줄 도구(비교 시험용).
//! 사용법: cargo run -p payroll --example generate -- [--monthly | --deferred] 원천.xlsx... 결과.xlsx
//! `--monthly`를 주면 월별 신고(월별 시트)로, 없으면 반기 신고(반기별 시트)로 만든다.
//! `--deferred`는 익월지급 반기 신고(전년도 12월 급여대장 포함)다.

fn main() {
    let mut args: Vec<String> = std::env::args().skip(1).collect();
    let monthly = args.first().is_some_and(|a| a == "--monthly");
    if monthly {
        args.remove(0);
    }
    let deferred = args.first().is_some_and(|a| a == "--deferred");
    if deferred {
        args.remove(0);
    }
    if !(13..=20).contains(&args.len()) {
        eprintln!("[--monthly | --deferred] 원천 엑셀 12~19개 결과.xlsx");
        std::process::exit(2);
    }
    let (inputs, out) = args.split_at(args.len() - 1);
    let run = || -> Result<(), String> {
        let sources = inputs.iter().map(|p| payroll::Sheet::read(p.as_ref())).collect::<Result<Vec<_>, _>>()?;
        let mut ledger = payroll::Ledger::build(&sources)?;
        ledger.semiannual = !monthly;
        ledger.deferred = deferred;
        payroll::save(out[0].as_ref(), &ledger, &sources, false)
    };
    if let Err(e) = run() {
        eprintln!("{e}");
        std::process::exit(1);
    }
}
