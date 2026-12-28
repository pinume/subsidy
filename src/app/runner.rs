use std::panic::{self, AssertUnwindSafe};
use std::path::{Path, PathBuf};

use crate::io::paths::ensure_output_dir;
use crate::io::publisher;
use crate::io::xlsx_writer::write_table;
use crate::jobs::{self, Job};
use crate::model::{ProcessError, Table};
use crate::reporting::summary_data::AnomalyColors;

/// 按注册顺序依次执行全部数据类别（含可选智能家居回款）；单个类别失败或 panic 不中断其余类别，
/// 逐项报告各自的成功或失败结果。
pub fn run_all(input_dir: &Path) -> Result<bool, ProcessError> {
    let cleaned = ensure_output_dir(input_dir)?;
    let _lock = acquire_run_lock(&cleaned)?;
    let (cleaning_ok, has_smart_home_refund, colors, ctx) = clean_all(input_dir);
    let reports_ok = super::reports::run_all(
        input_dir,
        &cleaned,
        cleaning_ok,
        has_smart_home_refund,
        &colors,
        Some(&ctx),
    );
    Ok(cleaning_ok && reports_ok)
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum JobOutcome {
    Succeeded,
    Skipped,
    Failed,
}

fn clean_all(input_dir: &Path) -> (bool, bool, AnomalyColors, jobs::PipelineContext) {
    let mut ctx = jobs::PipelineContext::new();
    let mut colors = AnomalyColors::default();
    let registry = jobs::registry();
    let mut succeeded = 0usize;
    let mut failed = 0usize;
    let mut has_smart_home_refund = false;

    for job in registry {
        match execute(*job, input_dir, &mut ctx, &mut colors) {
            JobOutcome::Succeeded => {
                succeeded += 1;
                if job.category() == jobs::Category::RefundSmartHome {
                    has_smart_home_refund = true;
                }
            }
            JobOutcome::Skipped => {}
            JobOutcome::Failed => failed += 1,
        }
    }

    println!("--------------------------------------------------");
    println!(
        "全部类别执行完毕：共 {} 项，成功 {}，失败 {}。",
        succeeded + failed,
        succeeded,
        failed
    );
    (failed == 0, has_smart_home_refund, colors, ctx)
}

fn execute(
    job: &dyn Job,
    input_dir: &Path,
    ctx: &mut jobs::PipelineContext,
    colors: &mut AnomalyColors,
) -> JobOutcome {
    let title = job.title();
    let outcome = process(job, input_dir, ctx, colors);

    match outcome {
        Ok(Some(path)) => {
            println!("[{title}] 处理成功：{}", path.display());
            if job.category() == jobs::Category::Coupons {
                ctx.print_stats();
            }
            JobOutcome::Succeeded
        }
        Ok(None) => {
            println!("[{title}] 未找到同年份源文件，跳过。");
            JobOutcome::Skipped
        }
        Err(error) => {
            println!("[{title}] 处理失败：{error}");
            JobOutcome::Failed
        }
    }
}

fn process(
    job: &dyn Job,
    input_dir: &Path,
    ctx: &mut jobs::PipelineContext,
    colors: &mut AnomalyColors,
) -> Result<Option<PathBuf>, ProcessError> {
    // 用 catch_unwind 隔离单个任务的 panic，避免其中断批量执行或整个程序。
    panic::catch_unwind(AssertUnwindSafe(|| {
        let Some(table) = job.run_optional_shared(input_dir, ctx)? else {
            let output_dir = ensure_output_dir(input_dir)?;
            remove_stale_xlsx(&output_dir, job.output_stem())?;
            return Ok(None);
        };
        let path = publish(job, input_dir, &table)?;
        colors.record_table(job.category(), &table);
        Ok(Some(path))
    }))
    .unwrap_or_else(|payload| {
        Err(ProcessError::Read(format!(
            "处理过程中发生程序内部错误：{}",
            panic_message(payload.as_ref())
        )))
    })
}

pub(super) fn remove_stale_xlsx(dir: &Path, stem: &str) -> Result<(), ProcessError> {
    let path = dir.join(format!("{stem}.xlsx"));
    match std::fs::remove_file(&path) {
        Ok(()) => Ok(()),
        Err(error) if error.kind() == std::io::ErrorKind::NotFound => Ok(()),
        Err(error) => Err(error.into()),
    }
}

fn publish(job: &dyn Job, input_dir: &Path, table: &Table) -> Result<PathBuf, ProcessError> {
    let output_dir = ensure_output_dir(input_dir)?;
    publisher::write_and_publish(&output_dir, job.output_stem(), |temp| {
        write_table(table, temp)
    })
    .map(|(path, ())| path)
}

pub(super) fn panic_message(payload: &(dyn std::any::Any + Send)) -> String {
    payload
        .downcast_ref::<&str>()
        .copied()
        .or_else(|| payload.downcast_ref::<String>().map(String::as_str))
        .unwrap_or("未知错误")
        .to_string()
}

fn acquire_run_lock(output: &Path) -> Result<std::fs::File, ProcessError> {
    let path = output.join(".combine.lock");
    let file = std::fs::OpenOptions::new()
        .read(true)
        .write(true)
        .create(true)
        .truncate(false)
        .open(&path)?;
    file.try_lock().map_err(|error| {
        std::io::Error::other(format!(
            "无法取得运行锁 {}：{error}；已有任务运行或文件系统不支持文件锁",
            path.display()
        ))
    })?;
    Ok(file) // The OS releases the lock when this handle closes, including process termination.
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::model::{Column, ColumnType, Row, Value};
    use crate::test_support::unique_temp_path;

    struct SampleJob(bool);
    impl Job for SampleJob {
        fn category(&self) -> jobs::Category {
            jobs::Category::Invoice
        }
        fn title(&self) -> &'static str {
            "sample"
        }
        fn output_stem(&self) -> &'static str {
            if self.0 { "first" } else { "second" }
        }
        fn run_in_context(
            &self,
            _: &Path,
            _: &mut jobs::PipelineContext,
        ) -> Result<Table, ProcessError> {
            #[cfg(test)]
            publisher::fault("business")?;
            Ok(Table {
                columns: vec![Column {
                    name: "value",
                    ty: ColumnType::Text,
                }],
                rows: vec![Row {
                    values: vec![Value::Text("new".into())],
                    fill: None,
                }],
            })
        }
    }

    #[test]
    fn a_second_lock_on_the_same_output_fails_until_the_first_is_dropped() {
        let base = unique_temp_path("run-lock");
        let input = base.join("input");
        std::fs::create_dir_all(&input).unwrap();
        let output = ensure_output_dir(&input).unwrap();
        let first = acquire_run_lock(&output).unwrap();
        let error = acquire_run_lock(&output).unwrap_err();
        assert!(error.to_string().contains("无法取得运行锁"), "{error}");
        drop(first);
        let _second = acquire_run_lock(&output).unwrap();
        std::fs::remove_dir_all(base).unwrap();
    }

    #[test]
    fn all_lifecycle_failures_are_isolated_and_next_category_publishes() {
        for stage in ["business", "write", "replace"] {
            for panic in [false, true] {
                let base = unique_temp_path("runner-faults");
                let input = base.join("input");
                std::fs::create_dir_all(&input).unwrap();
                let output = ensure_output_dir(&input).unwrap();
                let old = output.join("first.xlsx");
                std::fs::write(&old, b"old").unwrap();
                publisher::inject(&[(stage, panic)]);
                let mut ctx = jobs::PipelineContext::new();
                let mut colors = AnomalyColors::default();
                let error = process(&SampleJob(true), &input, &mut ctx, &mut colors).unwrap_err();
                assert!(error.to_string().contains(stage), "{error}");
                assert_eq!(std::fs::read(&old).unwrap(), b"old");
                assert_eq!(std::fs::read_dir(&output).unwrap().count(), 1);
                assert!(
                    process(&SampleJob(false), &input, &mut ctx, &mut colors)
                        .unwrap()
                        .unwrap()
                        .is_file()
                );
                assert_eq!(std::fs::read_dir(&output).unwrap().count(), 2);
                std::fs::remove_dir_all(base).unwrap();
            }
        }
    }

    #[test]
    fn skipped_optional_job_removes_stale_output_while_failure_preserves_it() {
        struct OptionalSampleJob(Result<Option<()>, &'static str>);
        impl Job for OptionalSampleJob {
            fn category(&self) -> jobs::Category {
                jobs::Category::RefundSmartHome
            }
            fn title(&self) -> &'static str {
                "optional-sample"
            }
            fn output_stem(&self) -> &'static str {
                "回款明细智能家居"
            }
            fn run_in_context(
                &self,
                _: &Path,
                _: &mut jobs::PipelineContext,
            ) -> Result<Table, ProcessError> {
                unreachable!()
            }
            fn run_optional_shared(
                &self,
                _: &Path,
                _: &mut jobs::PipelineContext,
            ) -> Result<Option<std::rc::Rc<Table>>, ProcessError> {
                match self.0 {
                    Ok(None) => Ok(None),
                    Err(msg) => Err(ProcessError::Read(msg.into())),
                    Ok(Some(())) => unreachable!(),
                }
            }
        }

        let base = unique_temp_path("runner-stale-optional");
        let input = base.join("input");
        std::fs::create_dir_all(&input).unwrap();
        let output = ensure_output_dir(&input).unwrap();
        let stale = output.join("回款明细智能家居.xlsx");
        std::fs::write(&stale, b"old smart home").unwrap();

        let mut ctx = jobs::PipelineContext::new();
        let mut colors = AnomalyColors::default();
        // 失败路径必须保留旧文件。
        assert!(
            process(
                &OptionalSampleJob(Err("boom")),
                &input,
                &mut ctx,
                &mut colors
            )
            .is_err()
        );
        assert_eq!(std::fs::read(&stale).unwrap(), b"old smart home");

        // 明确跳过（Ok(None)）时清理过期产物。
        assert!(
            process(&OptionalSampleJob(Ok(None)), &input, &mut ctx, &mut colors)
                .unwrap()
                .is_none()
        );
        assert!(!stale.exists());
        std::fs::remove_dir_all(base).unwrap();
    }
}
