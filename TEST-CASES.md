# Manual test cases

Run `NormalizeCjkLatinSpacingV2` on a disposable Word document containing these lines.

| Input | Expected output |
| --- | --- |
| `采用 Python 3.12 实现` | `采用Python 3.12实现` |
| `Python 中文` | `Python中文` |
| `中文 Python` | `中文Python` |
| `共有 128 个计算单元` | `共有128个计算单元` |
| `Python 3.12` | unchanged |
| `Visual Studio 2022` | unchanged |
| `2.13 情况说明` | unchanged |
| `4.5.1 实施细节` | unchanged |
| `第 2.13 节介绍 FPGA` | `第2.13节介绍FPGA` |

For Unicode-space diagnostics, select a short sample and run `InspectSelectedUnicode`.
