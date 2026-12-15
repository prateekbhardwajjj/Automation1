import os
import subprocess
import sys

# -------- CONFIG --------
# The file names MUST match your actual filenames
STEPP1 = "step1_add_title.py"
STEPP2 = "step2_clean_top.py"
STEPP3 = "step3_clean_bottom.py"
STEPP4 = "step4_align_soft_enter.py"
STEPP5 = "step5_align_misaligned.py"
STEPP6 = "step6_align_misaligned2.py"

STEPS = [STEPP1,STEPP2, STEPP3, STEPP4, STEPP5, STEPP6]


def run_step(script_name):
    if not os.path.exists(script_name):
        print(f"❌ ERROR: {script_name} not found.")
        return False

    print("\n" + "=" * 60)
    print(f"▶️  Running: {script_name}")
    print("=" * 60)

    result = subprocess.run([sys.executable, script_name])

    if result.returncode != 0:
        print(f"❌ FAILED: {script_name} (exit code {result.returncode})")
        return False

    print(f"✅ Completed: {script_name}")
    return True


if __name__ == "__main__":
    print("\n🚀 Starting FULL PIPELINE...\n")

    for step in STEPS:
        ok = run_step(step)
        if not ok:
            print("\n❌ Pipeline stopped due to error.")
            sys.exit(1)

    print("\n🎉 ALL STEPS COMPLETED SUCCESSFULLY!\n")
