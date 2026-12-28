# Estimating Steam prices with a fixed sampling budget

**Python · Survey sampling**  |  [Full analysis](steam_analiz.py) · [Report](report.pdf) · [Results](analiz_ciktisi.txt)

![Neyman allocation moves 314 observations to Action from Adventure and RPG.](results.png)

With 2,143 observations available, should we sample each genre in proportion to its size? Action games have more price variation. Giving them 1,700 slots instead of 1,386 reduces the theoretical variance of the estimated mean price by 9.12% under equal costs.

Run `python compare.py` offline to reconstruct both allocations from the rounded population summaries in my IST309 study. The study retained 46,981 of 156,468 rows. It covers paid titles released in 2015–2025 with at least one review. The first recognized genre determines eligibility. Results do not generalize to free titles.

Optional data refresh with Python 3.10+, pandas 2+ and requests: run `python prepare.py`. Adapted from Appendix A. Downloads the [live CSV](https://huggingface.co/datasets/FronkonGames/steam-games-dataset) and prints group statistics. The source changes over time. Record the revision before comparing against the report.

## Run the full coursework analysis
[Study report](report.pdf) · [Numerical results](analiz_ciktisi.txt) · [Samples and figures](samples-and-figures.zip)

The primary script is [steam_analiz.py](steam_analiz.py). Run `python -m pip install -r requirements.txt` and run `python steam_analiz.py` in a working copy. Keep steam_kitle_2015_2025.csv and temizleme_ozeti.json beside the script. The offline run regenerates results, three samples and charts with seed 42. The numerical text output was checked against the submitted results. The optional --refresh flag requires requests and replaces the local snapshot.

| Design | Population | Observations |
|---|---|---:|
| Stratified | Three genres | 2,143 |
| Simple random | RPG only | 288 |
| Systematic | RPG only | 378 |

The RPG results apply only to that genre. The archive preserves the submitted samples and plots independently of subsequent runs. The supplied report builder rapor_olustur.py uses python-docx, lxml, pypdf and a Windows Chrome path for PDF export. Run the full analysis first. The report builder was not retested.

The online dependency is loaded only for downloads and temporary filenames are unique. The earlier compare.py and prepare.py are supplementary examples adapted with AI assistance.
