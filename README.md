# FASTA Mutation Analysis Pipeline

This project performs codon-level mutation analysis between wild-type and mutant DNA sequences provided in FASTA format using Biopython.

The pipeline detects biologically relevant mutations, annotates codon and amino acid changes, and exports results in professional Excel and CSV formats.

---

## Features
- Reads wild-type and mutant DNA sequences from FASTA files
- Detects all nucleotide-level mutations
- Identifies affected codons and amino acid changes
- Classifies mutations as Silent, Missense, or Nonsense
- Filters biologically significant mutations (Missense & Nonsense)
- Exports formatted Excel and CSV reports
- Generates a summary sheet with mutation statistics

---

## Requirements
- Python 3.8 or higher
- Biopython
- openpyxl

Install dependencies using:

```bash
pip install -r requirements.txt
