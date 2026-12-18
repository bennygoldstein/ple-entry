import csv
import math

def check_calculations():
    print("Running design checks against governing rules...")
    
    # Check 1: Cetegen frequency & period
    D = 3.00 # m
    f_theory = 1.50 * (D ** -0.5) # Hz
    T_theory = 1.0 / f_theory # s
    print(f"Check 1 - Cetegen correlation: D = {D:.2f} m -> f = {f_theory:.4f} Hz ({f_theory:.2f} Hz), T = {T_theory:.4f} s ({T_theory:.2f} s)")
    assert round(f_theory, 2) == 0.87, f"Frequency mismatch: {f_theory}"
    assert round(T_theory, 2) == 1.15, f"Period mismatch: {T_theory}"

    # Check 2: Attempt 3 period and agreement
    T_run = 1.15 # s
    f_run = 1.0 / T_run # Hz
    diff_pct = abs(T_run - T_theory) / T_theory * 100.0
    print(f"Check 2 - Run agreement: T_run = {T_run:.2f} s -> f_run = {f_run:.4f} Hz ({f_run:.2f} Hz), diff = {diff_pct:.2f}% (approx 0.4%)")
    assert diff_pct < 0.5, f"Discrepancy too large: {diff_pct}"

    # Check 3: Largest writeInterval (>= 25 samples per period)
    max_write_interval = T_theory / 25.0
    print(f"Check 3 - writeInterval: T / 25 = {T_theory:.6f} / 25 = {max_write_interval:.6f} s -> standard rounded to 4 decimals: 0.0460 s")
    assert round(max_write_interval, 4) == 0.0462, f"writeInterval calculation: {max_write_interval}"
    # Standard specifies 0.0460 s
    write_interval_standard = 0.0460
    assert write_interval_standard <= max_write_interval

    # Check 4: Shortest endTime (>= 20 puffing periods post-transient)
    min_end_time = 20.0 * T_theory
    print(f"Check 4 - endTime: 20 * T = 20 * {T_theory:.4f} = {min_end_time:.4f} s -> standard rounded: 23.00 s")
    assert round(min_end_time, 0) == 23.0

    # Check 5: Runtime projection rate off fine grid
    fine_wall_clock_sec = 5 * 3600 + 45 * 60 # 5h 45m = 20700 s
    fine_sim_time = 40.00 # s
    rate_sec_per_sec = fine_wall_clock_sec / fine_sim_time # s wall / s sim
    print(f"Check 5 - Benchmark rate: 20700 s / 40 s = {rate_sec_per_sec:.2f} s wall per s sim ({rate_sec_per_sec/60:.4f} min/s)")
    assert rate_sec_per_sec == 517.5

    # Check 6: One case wall clock (23.00 s)
    case1_sec = 23.00 * rate_sec_per_sec # 11902.5 s
    case1_hours = int(case1_sec // 3600)
    case1_mins = int(round((case1_sec % 3600) / 60.0))
    print(f"Check 6 - One case (23.00 s): {case1_sec:.2f} s -> {case1_hours}h {case1_mins}m")
    assert (case1_hours, case1_mins) == (3, 18), f"One case wall clock mismatch: {case1_hours}h {case1_mins}m"

    # Check 7: Full matrix (6 cases, 23.00 s each)
    matrix_sec = 6 * case1_sec # 71415.0 s
    matrix_hours = int(matrix_sec // 3600)
    matrix_mins = int(round((matrix_sec % 3600) / 60.0))
    print(f"Check 7 - Full matrix (6 cases): {matrix_sec:.2f} s -> {matrix_hours}h {matrix_mins}m")
    assert (matrix_hours, matrix_mins) == (19, 50), f"Matrix wall clock mismatch: {matrix_hours}h {matrix_mins}m"

    # Check 8: Attempt 3 wall clock
    attempt3_sec = 6 * 3600 + 41 * 60 # 6h 41m = 24060 s
    ratio = attempt3_sec / case1_sec
    print(f"Check 8 - Attempt 3 vs Authorized case: {attempt3_sec} s vs {case1_sec} s -> ratio = {ratio:.2f}x (consumed {ratio*100 - 100:.1f}% more time)")
    assert round(ratio, 2) == 2.02

    # Check 9: LES resolution index D* / dx
    # D* = 3.76 m, dx = 0.50 m
    D_star = 3.76
    dx = 0.50
    res_index = D_star / dx
    print(f"Check 9 - D*/dx = {D_star} / {dx} = {res_index:.2f} (in band [5, 10])")
    assert 5.0 <= res_index <= 10.0

    print("ALL DESIGN CALCULATIONS PASS!")

if __name__ == '__main__':
    check_calculations()
