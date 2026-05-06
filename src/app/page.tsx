"use client";

import { FormEvent, useMemo, useState } from "react";
import styles from "./page.module.css";

type CleanerSummary = {
  cleaner: string;
  total: number;
  byType: Record<string, number>;
  huisdieren: number;
  bedOpmaak: number;
  isAgency?: boolean;
  agencyCode?: string;
  members?: CleanerSummary[];
};

type AnalysisResult = {
  fileName: string;
  sheetName: string;
  headerRowNumber: number;
  typeColumn: string;
  employeeColumn: string;
  huisdierenColumn: string | null;
  bedOpmaakColumn: string | null;
  processedRows: number;
  skippedBlankEmployees: number;
  sharedRows: number;
  agencyTotal: number;
  huisdierenTotal: number;
  bedOpmaakTotal: number;
  types: string[];
  summary: CleanerSummary[];
};

const numberFormatter = new Intl.NumberFormat("nl-BE", {
  minimumFractionDigits: 0,
  maximumFractionDigits: 2,
});

function formatCount(value: number): string {
  return numberFormatter.format(value);
}

function csvEscape(value: string | number): string {
  const stringValue = String(value);
  return /[",\n;]/.test(stringValue) ? `"${stringValue.replaceAll('"', '""')}"` : stringValue;
}

function memberTypeBreakdown(member: CleanerSummary, types: string[]) {
  const parts = types
    .filter((type) => (member.byType[type] ?? 0) > 0)
    .map((type) => `${type}: ${formatCount(member.byType[type] ?? 0)}`);

  if (member.huisdieren > 0) {
    parts.push(`Huisdieren: ${formatCount(member.huisdieren)}`);
  }

  if (member.bedOpmaak > 0) {
    parts.push(`Bed opmaak: ${formatCount(member.bedOpmaak)}`);
  }

  return parts.join(" • ");
}

export default function Home() {
  const [file, setFile] = useState<File | null>(null);
  const [result, setResult] = useState<AnalysisResult | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [isLoading, setIsLoading] = useState(false);

  const typeTotals = useMemo(() => {
    if (!result) return {};

    return result.types.reduce<Record<string, number>>((totals, type) => {
      totals[type] = result.summary.reduce((sum, row) => sum + (row.byType[type] ?? 0), 0);
      return totals;
    }, {});
  }, [result]);

  const grandTotal = useMemo(() => {
    if (!result) return 0;
    return result.summary.reduce((sum, row) => sum + row.total, 0);
  }, [result]);

  const huisdierenTotal = useMemo(() => {
    if (!result) return 0;
    return result.summary.reduce((sum, row) => sum + row.huisdieren, 0);
  }, [result]);

  const bedOpmaakTotal = useMemo(() => {
    if (!result) return 0;
    return result.summary.reduce((sum, row) => sum + row.bedOpmaak, 0);
  }, [result]);

  async function handleSubmit(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();

    if (!file) {
      setError("Choose an Excel file first.");
      return;
    }

    const formData = new FormData();
    formData.append("file", file);

    setIsLoading(true);
    setError(null);
    setResult(null);

    try {
      const response = await fetch("/api/analyze", {
        method: "POST",
        body: formData,
      });

      const payload = await response.json();

      if (!response.ok) {
        throw new Error(payload.error ?? "The file could not be analyzed.");
      }

      setResult(payload);
    } catch (caughtError) {
      setError(caughtError instanceof Error ? caughtError.message : "The file could not be analyzed.");
    } finally {
      setIsLoading(false);
    }
  }

  function downloadCsv() {
    if (!result) return;

    const header = ["Niveau", "Medewerker / Uitzendbureau", ...result.types, "Huisdieren", "Bed opmaak", "Totaal"];
    const rows = result.summary.flatMap((summaryRow) => {
      const mainRow = [
        summaryRow.isAgency ? "Uitzendbureau totaal" : "Medewerker",
        summaryRow.isAgency && summaryRow.agencyCode
          ? `${summaryRow.cleaner} (${summaryRow.agencyCode})`
          : summaryRow.cleaner,
        ...result.types.map((type) => formatCount(summaryRow.byType[type] ?? 0)),
        formatCount(summaryRow.huisdieren),
        formatCount(summaryRow.bedOpmaak),
        formatCount(summaryRow.total),
      ];

      const memberRows = summaryRow.members?.map((member) => [
        "Uitzendbureau medewerker",
        member.cleaner,
        ...result.types.map((type) => formatCount(member.byType[type] ?? 0)),
        formatCount(member.huisdieren),
        formatCount(member.bedOpmaak),
        formatCount(member.total),
      ]);

      return [mainRow, ...(memberRows ?? [])];
    });

    const totalRow = [
      "Totaal",
      "Totaal",
      ...result.types.map((type) => formatCount(typeTotals[type] ?? 0)),
      formatCount(huisdierenTotal),
      formatCount(bedOpmaakTotal),
      formatCount(grandTotal),
    ];

    const csv = [header, ...rows, totalRow]
      .map((row) => row.map(csvEscape).join(";"))
      .join("\n");

    const blob = new Blob([csv], { type: "text/csv;charset=utf-8" });
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = url;
    link.download = "cleaning-summary.csv";
    link.click();
    URL.revokeObjectURL(url);
  }

  return (
    <main className={styles.main}>
      <section className={styles.hero}>
        <p className={styles.eyebrow}>Planning analyzer</p>
        <h1>Totals per cleaner and house type</h1>
        <p className={styles.description}>
          Upload your Excel planning file. Rows without a cleaner are skipped. Rows with cleaners separated by +
          are split equally. Names starting with PO, PF, PS or YO are grouped under their uitzendbureau company totals.
          The HSD column is shown as Huisdieren, and Bed opmaak is counted as its own total.
        </p>
      </section>

      <form className={styles.uploadCard} onSubmit={handleSubmit}>
        <label className={styles.fileLabel}>
          Excel file
          <input
            type="file"
            accept=".xlsx,.xls,.xlsm"
            onChange={(event) => {
              setFile(event.target.files?.[0] ?? null);
              setError(null);
              setResult(null);
            }}
          />
        </label>

        <button className={styles.primaryButton} type="submit" disabled={!file || isLoading}>
          {isLoading ? "Analyzing..." : "Analyze planning"}
        </button>
      </form>

      {error && <div className={styles.errorBox}>{error}</div>}

      {result && (
        <section className={styles.results}>
          <div className={styles.resultsHeader}>
            <div>
              <p className={styles.eyebrow}>Results</p>
              <h2>{result.fileName}</h2>
            </div>
            <button className={styles.secondaryButton} type="button" onClick={downloadCsv}>
              Download CSV
            </button>
          </div>

          <div className={styles.statsGrid}>
            <article>
              <span>Sheet</span>
              <strong>{result.sheetName}</strong>
            </article>
            <article>
              <span>Cleaned houses</span>
              <strong>{formatCount(result.processedRows)}</strong>
            </article>
            <article>
              <span>Uitzendbureau total</span>
              <strong>{formatCount(result.agencyTotal)}</strong>
            </article>
            <article>
              <span>Huisdieren</span>
              <strong>{formatCount(huisdierenTotal)}</strong>
            </article>
            <article>
              <span>Bed opmaak</span>
              <strong>{formatCount(bedOpmaakTotal)}</strong>
            </article>
            <article>
              <span>Blank cleaner rows skipped</span>
              <strong>{formatCount(result.skippedBlankEmployees)}</strong>
            </article>
            <article>
              <span>Shared rows</span>
              <strong>{formatCount(result.sharedRows)}</strong>
            </article>
          </div>

          <div className={styles.tableWrap}>
            <table className={styles.resultTable}>
              <thead>
                <tr>
                  <th>Medewerker / Uitzendbureau</th>
                  {result.types.map((type) => (
                    <th key={type}>{type}</th>
                  ))}
                  <th>Huisdieren</th>
                  <th>Bed opmaak</th>
                  <th>Totaal</th>
                </tr>
              </thead>
              <tbody>
                {result.summary.map((summaryRow) => (
                  <tr key={`${summaryRow.isAgency ? "agency" : "cleaner"}-${summaryRow.cleaner}`}>
                    <th className={summaryRow.isAgency ? styles.agencyHeaderCell : undefined}>
                      {summaryRow.isAgency ? (
                        <details className={styles.memberDetails}>
                          <summary>
                            <span>{summaryRow.cleaner}</span>
                            <small>
                              {summaryRow.agencyCode} • {summaryRow.members?.length ?? 0} medewerkers
                            </small>
                          </summary>

                          <div className={styles.memberList}>
                            {summaryRow.members?.map((member) => (
                              <article key={member.cleaner}>
                                <div>
                                  <strong>{member.cleaner}</strong>
                                  <span>{memberTypeBreakdown(member, result.types)}</span>
                                </div>
                                <b>{formatCount(member.total)}</b>
                              </article>
                            ))}
                          </div>
                        </details>
                      ) : (
                        summaryRow.cleaner
                      )}
                    </th>
                    {result.types.map((type) => (
                      <td key={type}>{formatCount(summaryRow.byType[type] ?? 0)}</td>
                    ))}
                    <td>{formatCount(summaryRow.huisdieren)}</td>
                    <td>{formatCount(summaryRow.bedOpmaak)}</td>
                    <td className={styles.totalCell}>{formatCount(summaryRow.total)}</td>
                  </tr>
                ))}
              </tbody>
              <tfoot>
                <tr>
                  <th>Totaal</th>
                  {result.types.map((type) => (
                    <td key={type}>{formatCount(typeTotals[type] ?? 0)}</td>
                  ))}
                  <td>{formatCount(huisdierenTotal)}</td>
                  <td>{formatCount(bedOpmaakTotal)}</td>
                  <td>{formatCount(grandTotal)}</td>
                </tr>
              </tfoot>
            </table>
          </div>
        </section>
      )}
    </main>
  );
}
