# LDS Polygynist Marriage Network

This repository contains the data, code and files for my final short project (Option 2A) for MACS 40101: Social Network Analysis, Fall 2026. I collect new network data on the plural marriages of the Latter-day Saint leaders. The network has 226 people (13 men and 213 women) and 231 documented marriages or sealings.

## Repository Structure
Replication data, papers, and files can be found throughout the repository. To see the data collection process, view Section 1 in `final_project_sagers.Rmd`.
```
macs_40101_lds/
├── data/                               # network data (IDs 1–226 match across all files)
│   ├── lds_wives_adj_mat_FINAL.xlsx    # 226 × 226 adjacency matrix (1 = marriage or sealing)
│   ├── lds_node_attributes.xlsx        # node list: name, birth/death year, gender, prophet, first_presidency
│   └── lds_edge_attributes.xlsx        # edge list: husband_id, wife_id, marriage year, spouses' ages, wife's marriage number
│
├── papers/                             # starting point for data collection
│   ├── wives_scraper.py                # scrapes the published wife tables into Excel
│   └── lds_wives.xlsx                  # scraper output: leader × wife matrix and wife details
│
├── wives_scraper.py                    # pdf scraper to collect starting data
|
└── project/                            # analysis and write-up
    ├── final_project_sagers.Rmd        # code, written analysis and citations
    ├── final_project_sagers.pdf        # knitted output
    ├── final_project_sagers.R          # R file with only the project's code
    └── references.bib                  # bibliography
```

## Sources

The starting data come from Compton (1996), Johnson (1987) and Kimball (1975). Marriages for the remaining leaders were verified against records on FamilySearch. Full citations are in `references.bib`.
