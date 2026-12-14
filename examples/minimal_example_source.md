# Synthetic Source for the Minimal Example

> SYNTHETIC EXAMPLE ONLY. All study names, measurements, and claims below are invented solely to test the Skill's citation and validation pipeline. This is not an official competition case, a real paper, or evidence for a scientific conclusion.

## Page 1 — Problem and Table 1

Dense attention reaches 31.4 GB peak VRAM at 32k tokens; fixed-window truncation omits 18.6% of relevant lab findings. Longitudinal patient histories exceed 16k-32k tokens, exceeding a 24 GB GPU under the synthetic setup.

## Page 3 — Method, Fig. 2, and Eq. (2)

The router prunes 55% of low-salience blocks while adding 1.2% parameters. Stage 1 ranks 128-token blocks by query relevance. Stage 2 uses an entity-anchor guard for rare drug and laboratory mentions and requires no external biomedical NER model at inference.

## Page 4 — Eq. (6)

The synthetic kernel sensitivity audit reports stable behavior across block sizes 64, 128, and 256 on A100/RTX4090 hardware.

## Page 6 — Table 3

All methods share the same pretrained backbone, prompt template, 32k context window, and 3-seed evaluation harness on 3 public English biomedical QA datasets (n=4,200).

| Method | Peak VRAM | Biomed F1 | Fits 24 GB |
| --- | ---: | ---: | --- |
| Dense Baseline | 31.4 GB | 84.4 ± 0.4 | No |
| Sliding Window | 17.9 GB | 76.8 ± 0.7 | Yes |
| INT8 KV-Cache | 22.6 GB | 83.0 ± 0.5 | Yes |
| Ours (Sparse) | 18.2 GB | 84.1 ± 0.4 | Yes |

Peak VRAM drops 42.0% (31.4 GB to 18.2 GB) with F1 84.1 vs 84.4 (p=0.41). The 0.3-point difference is not statistically significant in this synthetic example.

## Page 7 — Fig. 4, Table 4, and Table 5

Prefill overhead is +4.8% while net decode throughput improves by +36%. Ablating the entity guard lowers rare-event recall from 86.2% to 79.8% (-6.4 pts). The full model therefore retains 86.2% rare adverse-event recall, compared with 79.8% without the guard.

## Pages 8–9 — Limitations and Conclusion

All experiments use retrospective public English datasets without prospective clinical deployment. INT4 quantization was not evaluated. Latency beyond 64k tokens is not profiled. Prospective multi-site validation, a clinical safety audit, and 64k latency profiling remain future work; clinical certification is not claimed.
