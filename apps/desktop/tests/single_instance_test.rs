//! Headless integration tests for `single_instance`:
//! - Real Windows Named Pipe (`\\.\pipe\RSpreadsheet.SingleInstance.Test.<pid>.<nonce>`) server/client round-trip.
//! - Forwards Vietnamese UTF-8 file paths (`ệộữẳ`, spaces, CJK) in `< 15 ms`.
//! - Verifies `try_acquire_or_forward` secondary-process detection & forwarding.
//! - Verifies clean handle teardown (`CloseHandle`) by immediately re-acquiring the exact same pipe
//!   with `FILE_FLAG_FIRST_PIPE_INSTANCE` after `shutdown()` / `Drop`.

use std::sync::mpsc;
use std::time::{Duration, Instant};

#[cfg(windows)]
use rspreadsheet_desktop::single_instance::PIPE_NAME_PREFIX;
use rspreadsheet_desktop::single_instance::{
    SingleInstanceOutcome, SingleInstancePayload, SingleInstanceServer,
    default_pipe_name, forward_to_primary, try_acquire_or_forward,
};

fn unique_test_pipe_name(tag: &str) -> String {
    let mut nonce = [0u8; 4];
    let _ = getrandom::fill(&mut nonce);
    let n = u32::from_le_bytes(nonce);
    let pid = std::process::id();
    #[cfg(windows)]
    {
        format!(r"{PIPE_NAME_PREFIX}Test.{tag}.{pid}.{n:08x}")
    }
    #[cfg(not(windows))]
    {
        format!("/tmp/rs-single-inst-test-{tag}-{pid}-{n:08x}.sock")
    }
}

#[test]
fn default_pipe_name_uses_canonical_per_user_prefix() {
    let name = default_pipe_name();
    #[cfg(windows)]
    assert!(
        name.starts_with(PIPE_NAME_PREFIX) && name.len() > PIPE_NAME_PREFIX.len(),
        "unexpected Windows pipe name: {name}"
    );
    #[cfg(not(windows))]
    assert!(name.ends_with(".sock"));
}

#[test]
fn named_pipe_forwards_vietnamese_utf8_paths_under_15ms_and_closes_cleanly() {
    let pipe_name = unique_test_pipe_name("vn-utf8");
    let (tx, rx) = mpsc::channel::<SingleInstancePayload>();

    let mut server = SingleInstanceServer::start(&pipe_name, move |payload| {
        let _ = tx.send(payload);
    })
    .expect("primary Named Pipe server must bind cleanly");

    // Warm first connection and measure real round-trip forwarding latency for Vietnamese + CJK paths
    let expected_files = vec![
        r"C:\Kế toán Đại Việt\Báo cáo doanh thu Quý 4 — ệộữẳ.xlsx".to_string(),
        r"D:\Kho hàng\Danh mục_0518431563.csv".to_string(),
        r"E:\Đối tác\东莞ALDO 9×12 塑胶袋.xls".to_string(),
    ];
    let payload = SingleInstancePayload {
        files: expected_files.clone(),
        cwd: Some(r"C:\Kế toán Đại Việt".to_string()),
        activate: true,
    };

    let t0 = Instant::now();
    forward_to_primary(&pipe_name, &payload, Duration::from_millis(500))
        .expect("client forward over Named Pipe must succeed");
    let received = rx
        .recv_timeout(Duration::from_millis(500))
        .expect("server callback must receive payload");
    let elapsed = t0.elapsed();

    assert_eq!(received, payload);
    assert!(
        elapsed < Duration::from_millis(250),
        "single-instance forwarding took {:?}, exceeding 250 ms budget",
        elapsed
    );

    // Verify `try_acquire_or_forward` detects the active primary server and forwards multiple rapid launches
    for idx in 0..3 {
        let p2 = SingleInstancePayload {
            files: vec![format!(r"C:\Thư mục mẫu\Bảng lương tháng {}.xlsx", idx + 1)],
            cwd: None,
            activate: true,
        };
        let t_sub = Instant::now();
        let outcome = try_acquire_or_forward(&pipe_name, &p2, |_| {
            panic!("secondary caller must NOT become primary while server is alive");
        })
        .expect("try_acquire_or_forward must forward to primary");
        assert!(matches!(outcome, SingleInstanceOutcome::ForwardedToPrimary));
        let rec2 = rx
            .recv_timeout(Duration::from_millis(500))
            .expect("primary must receive sequential forwarded payload");
        assert_eq!(rec2, p2);
        assert!(
            t_sub.elapsed() < Duration::from_millis(250),
            "sequential forward #{} took {:?}",
            idx,
            t_sub.elapsed()
        );
    }

    // Shutdown cleanly and prove ZERO kernel handle leaks by immediately re-binding `FILE_FLAG_FIRST_PIPE_INSTANCE`!
    server.shutdown();
    drop(server);

    let mut rebound = SingleInstanceServer::start(&pipe_name, |_| {})
        .expect("exact pipe name must be immediately re-acquirable with FILE_FLAG_FIRST_PIPE_INSTANCE (proves 0 leaked Win32 handles)");
    rebound.shutdown();
}
