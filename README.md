# Estimating Steam prices with a fixed sampling budget
With 2,143 observations available, should we sample each genre in proportion to its size? Action games have more price variation. Giving them 1,700 slots instead of 1,386 reduces the theoretical variance of the estimated mean price by 9.12% under equal costs.

Run `python compare.py` offline to reconstruct both allocations from the rounded population summaries in my IST309 study. The study retained 46,981 of 156,468 rows. It covers paid titles released in 2015–2025 with at least one review. The first recognized genre determines eligibility. Results do not generalize to free titles.

Optional data refresh with Python 3.10+, pandas 2+ and requests: run `python prepare.py`. Adapted from Appendix A. Downloads the [live CSV](https://huggingface.co/datasets/FronkonGames/steam-games-dataset) and prints group statistics. The source changes over time. Record the revision before comparing against the report.

## Reproduction notes
This portfolio version was reconstructed from my coursework with AI assistance. The original project files are not included.
Allocation arithmetic was checked offline. The live data refresh has not been run.
