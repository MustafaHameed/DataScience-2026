"""Chapter 6 - Simulating the base-rate fallacy.

The hand calculation in the chapter says an online-exam proctor that flags
99% of genuine misconduct and wrongly flags 1% of honest sittings produces
flags that are right only about 9% of the time when misconduct is 1 sitting
in 1,000. Do not take that on trust -- generate a million sittings and count.
"""
import numpy as np

rng = np.random.default_rng(42)


def simulate(n=1_000_000, base_rate=0.001, detection=0.99, false_flag=0.01):
    cheated = rng.random(n) < base_rate
    p_flag = np.where(cheated, detection, false_flag)
    flag = rng.random(n) < p_flag

    n_flags = flag.sum()
    n_true = (flag & cheated).sum()
    return {
        "misconduct": int(cheated.sum()),
        "flags": int(n_flags),
        "true flags": int(n_true),
        "precision": float(n_true / n_flags) if n_flags else float("nan"),
    }


print("--- as in the worked example ---")
for k, v in simulate().items():
    print(f"  {k:12s} {v}")

print("\n--- raising DETECTION from 99% to 99.9% barely helps ---")
print(f"  precision: {simulate(detection=0.999)['precision']:.4f}")

print("\n--- lowering FALSE FLAGS from 1% to 0.1% transforms it ---")
print(f"  precision: {simulate(false_flag=0.001)['precision']:.4f}")

print("""
The engineering priority that falls out of this:
in rare-event detection, effort spent reducing false flags is worth
vastly more than effort spent raising the detection rate.""")
