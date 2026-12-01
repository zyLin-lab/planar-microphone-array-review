# Planar Microphone Array Review

Figure-generation scripts and exported figures for a review of sound source localization and signal extraction using planar microphone arrays, with applications to machinery fault diagnosis.

## Research focus

The research focuses on sound source localization and signal extraction using planar microphone arrays, with applications to machinery fault diagnosis. It examines how array measurements can be used to locate acoustic sources and extract signals associated with machinery faults. A related direction is the development of acoustic detection systems for machinery condition monitoring and fault diagnosis.

## Download

The public archive is [Reproducible_Review_Figures_Code_v14_20261201_public.zip](Reproducible_Review_Figures_Code_v14_20261201_public.zip).

The scripts and figures are also available directly in this repository:

- `scripts/draw_architecture_figs.py`: generates the overview and classification figures.
- `scripts/run_review_illustrations.py`: generates the array, source-coherence, and steering-offset illustrations.
- `scripts/export_editable_pptx.py`: exports editable PowerPoint figures.
- `figures/`: exported PDF, PNG, and SVG figures, numerical results, and panel-alignment records.

This public edition is based on the v14 archive dated December 1, 2026. Two manuscript Word-export scripts containing author information and local machine paths were omitted. The figure-generation scripts and existing figure exports are retained as supplied.

## Running the figure scripts

The numerical scripts import NumPy, SciPy, and Matplotlib. The PowerPoint exporter also imports python-pptx.

```bash
python -m pip install numpy scipy matplotlib python-pptx
python scripts/draw_architecture_figs.py
python scripts/run_review_illustrations.py --data-root /path/to/public_benchmarks
```

The numerical script requires external benchmark recordings, which are not included in this repository. Its expected main input layout is:

```text
public_benchmarks/
├── cwru_bearing/
│   └── 130.mat
└── mimii_zenodo_3384388/
    └── 0_dB_pump/
        └── pump/
            ├── id_00/normal/00000000.wav
            └── id_02/normal/00000001.wav
```

The script also supports an optional sensitivity calculation using `6_dB_pump/pump/id_00/abnormal/00000000.wav` and `6_dB_pump/pump/id_00/abnormal/00000001.wav` under `mimii_zenodo_3384388/`.

For the PowerPoint exporter, set `PLANAR_BENCHMARK_DATA` to the benchmark directory before running `python scripts/export_editable_pptx.py`.

The archived scripts have not been rerun as part of this repository publication. The commands above describe their existing entry points; exact dependency versions were not recorded in the supplied archive.
