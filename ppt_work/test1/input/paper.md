# Adaptive Sampling for Efficient Evaluation

Authors: A. Example, B. Example

## Abstract
We introduce AdaSample, a lightweight adaptive sampling strategy for evaluating machine-learning models. Across three benchmarks, AdaSample reduces evaluation error by 32% while using 45% fewer samples than uniform sampling.

## Introduction
Large-scale evaluation is expensive. Uniform sampling can miss high-error regions. Our research question is whether error-aware sampling can reduce variance without introducing bias.

## Methods
We evaluate on three datasets with 120 test examples per dataset. The baseline uses uniform sampling with n = 120 examples. AdaSample selects examples by predicted error and uses n = 66 examples. We report mean accuracy over five seeds and a paired permutation test.

## Results
AdaSample reaches 91.4% accuracy, compared with 86.2% for the baseline (difference 5.2 percentage points, p = 0.003). Figure 1 shows that error decreases from 0.42 to 0.29. Table 1 summarizes the sample sizes and means. The effect is consistent across all three datasets.

## Limitations
The study covers three datasets and five seeds. The 95% confidence interval for the accuracy difference is 2.1 to 8.3 percentage points. The method assumes that predicted error is informative; this assumption may fail under distribution shift.

## Conclusion
Error-aware sampling improves accuracy by 5.2 points at 45% lower sample cost. Future work should test the method under distribution shift and with larger evaluation budgets.
