from Bio import SeqIO
from Bio.Seq import Seq
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
import csv


# ============================
# FUNCTION: Detect mutations
# ============================
def detect_mutations(wt_seq, mut_seq):
    """
    Detect all nucleotide mutations between wild-type and mutant sequences.
    Returns a list:
    [position, wt_base, mut_base, wt_codon, mut_codon, wt_aa, mut_aa, mut_type]
    """
    results = []

    for i in range(len(wt_seq)):
        if wt_seq[i] != mut_seq[i]:

            position = i + 1
            wt_base = wt_seq[i]
            mut_base = mut_seq[i]

            codon_index = i // 3
            codon_start = codon_index * 3
            codon_end = codon_start + 3

            wt_codon = wt_seq[codon_start:codon_end]
            mut_codon = mut_seq[codon_start:codon_end]

            wt_aa = str(Seq(wt_codon).translate())
            mut_aa = str(Seq(mut_codon).translate())

            if wt_aa == mut_aa:
                mut_type = "Silent"
            elif mut_aa == "*":
                mut_type = "Nonsense"
            else:
                mut_type = "Missense"

            results.append([
                position,
                wt_base,
                mut_base,
                wt_codon,
                mut_codon,
                wt_aa,
                mut_aa,
                mut_type
            ])

    return results


# ============================
# MAIN SCRIPT
# ============================
if __name__ == "__main__":

    # ---------- Input FASTA files ----------
    wild_file = "wild.fasta.py"
    mutant_file = "mutant.fasta.py"

    wild_records = list(SeqIO.parse(wild_file, "fasta"))
    mutant_records = list(SeqIO.parse(mutant_file, "fasta"))

    # ---------- Excel setup ----------
    wb = Workbook()
    ws = wb.active
    ws.title = "Mutation Report"

    headers = [
        "Gene",
        "Position",
        "WT Base",
        "Mut Base",
        "WT Codon",
        "Mut Codon",
        "WT Amino Acid",
        "Mut Amino Acid",
        "Mutation Type"
    ]
    ws.append(headers)

    # Header formatting
    header_fill = PatternFill("solid", fgColor="D9D9D9")
    header_font = Font(bold=True)
    for cell in ws[1]:
        cell.font = header_font
        cell.fill = header_fill

    # Mutation type colors
    missense_fill = PatternFill("solid", fgColor="FFF2CC")   # yellow
    nonsense_fill = PatternFill("solid", fgColor="F4CCCC")  # red

    # ---------- Summary counters ----------
    summary = {
        "Total": 0,
        "Missense": 0,
        "Nonsense": 0
    }
    gene_summary = {}

    # ---------- CSV setup ----------
    with open("mutation_report.csv", mode="w", newline="") as csv_file:
        csv_writer = csv.writer(csv_file)
        csv_writer.writerow(headers)

        # ---------- Analysis ----------
        for wt_rec, mut_rec in zip(wild_records, mutant_records):

            gene_id = wt_rec.id
            mutations = detect_mutations(
                str(wt_rec.seq),
                str(mut_rec.seq)
            )

            for m in mutations:

                # FILTER: keep only Missense & Nonsense
                if m[7] not in ["Missense", "Nonsense"]:
                    continue

                # Update summary counters
                summary["Total"] += 1
                summary[m[7]] += 1

                gene_summary.setdefault(gene_id, {"Missense": 0, "Nonsense": 0})
                gene_summary[gene_id][m[7]] += 1

                row = [
                    gene_id,
                    m[0],
                    m[1],
                    m[2],
                    m[3],
                    m[4],
                    m[5],
                    m[6],
                    m[7]
                ]

                ws.append(row)
                csv_writer.writerow(row)

                # Color mutation type cell
                last_row = ws.max_row
                if m[7] == "Missense":
                    ws.cell(row=last_row, column=9).fill = missense_fill
                elif m[7] == "Nonsense":
                    ws.cell(row=last_row, column=9).fill = nonsense_fill

    # ---------- Auto column width ----------
    for col in ws.columns:
        max_len = max(len(str(cell.value)) if cell.value else 0 for cell in col)
        ws.column_dimensions[col[0].column_letter].width = max_len + 2

    # ---------- Summary sheet ----------
    summary_ws = wb.create_sheet(title="Summary")

    summary_ws.append(["Metric", "Count"])
    summary_ws.append(["Total Mutations", summary["Total"]])
    summary_ws.append(["Missense Mutations", summary["Missense"]])
    summary_ws.append(["Nonsense Mutations", summary["Nonsense"]])

    summary_ws.append([])
    summary_ws.append(["Gene", "Missense", "Nonsense"])

    for gene, counts in gene_summary.items():
        summary_ws.append([
            gene,
            counts["Missense"],
            counts["Nonsense"]
        ])

    # Format summary header
    for cell in summary_ws[1]:
        cell.font = Font(bold=True)

    # ---------- Save Excel ----------
    wb.save("mutation_report.xlsx")

    print("✔ Excel saved: mutation_report.xlsx")
    print("✔ CSV saved: mutation_report.csv")



    




