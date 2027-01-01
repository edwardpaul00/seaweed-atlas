Repeat-pass run (27 Nov 2026) — how it was made
================================================
Same detector, same box, same parameters as the 30 Nov run, a different Sentinel-2 date.

  python pull_v3\pull_farms.py --out pull_v3\repeat --start 2026-11-26 --end 2026-11-28 --cloud 25 --max 2400

Scenes used: S2A_37MEN_20261127_1_L2A (cloud 21.2) + S2A_37MEP_20261127_1_L2A (cloud 6.4)
Result: 2,078 blocks, 1,179.8 ha.

Repeat flag (used by the Farms x2 layer): a 30 Nov block is "repeat-confirmed" when a 27 Nov
block sits within 250 m. 1,555 of 2,203 blocks (70.6%, 1,010.0 ha) are repeat-confirmed.
