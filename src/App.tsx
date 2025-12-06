import React, { useState, useEffect } from "react";
import * as XLSX from "xlsx";

type AnyRow = Record<string, any>;

const DATE_COL = "Дата";
const NAME_COL = "Документ";
const CREDIT_COL = "Кредит";
const DEBET_COL = "Дебет";

type NormalizedRow = {
  date: string;
  name: string;
  amount: number;
  source: "credit" | "debet";
  original: AnyRow;
};

function cellMatches(cell: any, target: string) {
  const s = String(cell ?? "")
    .replace(/\s+/g, " ")
    .trim()
    .toLowerCase();
  return s.includes(target.toLowerCase());
}

function normalizeDate(value: any): string {
  if (value instanceof Date) {
    return value.toISOString().slice(0, 10);
  }
  if (typeof value === "number") {
    const date = XLSX.SSF.parse_date_code(value);
    if (!date) return String(value);
    const yyyy = date.y;
    const mm = String(date.m).padStart(2, "0");
    const dd = String(date.d).padStart(2, "0");
    return `${yyyy}-${mm}-${dd}`;
  }
  return String(value ?? "").trim();
}

function normalizeAmount(value: any): number {
  if (typeof value === "number") return value;
  if (typeof value === "string") {
    const normalized = value.replace(/\s/g, "").replace(",", ".");
    const num = parseFloat(normalized);
    return isNaN(num) ? 0 : num;
  }
  return 0;
}

function makeKey(row: NormalizedRow): string {
  const amount = Math.round(row.amount * 100) / 100;
  return `${row.date}||${amount}`;
}

const App: React.FC = () => {
  const [debet, setDebet] = useState<AnyRow[]>();
  const [credit, setCredit] = useState<AnyRow[]>();
  const [error, setError] = useState<string | null>(null);

  const [uniqueCredit, setUniqueCredit] = useState<NormalizedRow[]>([]);
  const [uniqueDebet, setUniqueDebet] = useState<NormalizedRow[]>([]);

  const getFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    setError(null);

    try {
      const data = await file.arrayBuffer();
      const workbook = XLSX.read(data, { type: "array" });
      const firstSheetName = workbook.SheetNames[0];
      const sheet = workbook.Sheets[firstSheetName];

      const aoa: any[][] = XLSX.utils.sheet_to_json(sheet, {
        header: 1,
        defval: "",
      });

      // Шукаємо "Дата" (будь-де в рядку)
      let startIndex = aoa.findIndex((row) =>
        row.some((cell) => cellMatches(cell, "дата"))
      );

      // Шукаємо "Сальдо кінцеве" (будь-де в рядку)
      let endIndex = aoa.findIndex((row) =>
        row.some((cell) => cellMatches(cell, "сальдо кінцеве"))
      );

      // Якщо "Дата" не знайдено — пробуємо ще раз по першій колонці
      if (startIndex === -1) {
        const altStart = aoa.findIndex((row) => cellMatches(row[0], "дата"));
        startIndex = altStart;
      }

      // Якщо не знайшли кінець — беремо до кінця таблиці
      if (endIndex === -1) {
        endIndex = aoa.length;
      }

      if (startIndex === -1 || endIndex <= startIndex) {
        setError(
          'Не вдалось коректно знайти блок між "Дата" і "Сальдо кінцеве".'
        );
        return;
      }

      // тут ти вже зрізав як хотів
      const headerRow = aoa[startIndex].slice(0, 7);
      const dataRows = aoa.slice(startIndex + 2, endIndex - 1);

      console.log("Header Row:", headerRow);

      const jsonRows: AnyRow[] = dataRows.map((row) => {
        const obj: AnyRow = {};
        headerRow.forEach((headerCell, colIndex) => {
          const header = String(headerCell || "").trim();
          if (!header) return;
          obj[header] = row[colIndex];
        });
        return obj;
      });

      return jsonRows;
    } catch (err) {
      console.error(err);
      setError("Помилка при читанні файлу.");
    }
  };

  // нормалізація в єдину структуру
  function normalizeRows(
    rows: AnyRow[] | undefined,
    source: "credit" | "debet"
  ): NormalizedRow[] {
    if (!rows) return [];

    const amountCol = source === "credit" ? CREDIT_COL : DEBET_COL;

    return rows
      .map((r) => {
        const dateRaw = r[DATE_COL];
        const nameRaw = r[NAME_COL];
        const amountRaw = r[amountCol];

        const date = normalizeDate(dateRaw);
        const name = String(nameRaw ?? "").trim();
        const amount = normalizeAmount(amountRaw);

        return {
          date,
          name,
          amount,
          source,
          original: r,
        };
      })
      .filter((r) => r.date);
  }

  useEffect(() => {
    if (!credit || !debet) {
      setUniqueCredit([]);
      setUniqueDebet([]);
      return;
    }

    const creditNorm = normalizeRows(credit, "credit");
    const debetNorm = normalizeRows(debet, "debet");

    console.log("Normalized Credit:", creditNorm);
    console.log("Normalized Debet:", debetNorm);
    const creditKeys = new Set(creditNorm.map(makeKey));
    const debetKeys = new Set(debetNorm.map(makeKey));

    const onlyCredit = creditNorm.filter((r) => !debetKeys.has(makeKey(r)));
    const onlyDebet = debetNorm.filter((r) => !creditKeys.has(makeKey(r)));

    setUniqueCredit(onlyCredit);
    setUniqueDebet(onlyDebet);
  }, [credit, debet]);

  const handleExport = () => {
    if (!uniqueCredit.length && !uniqueDebet.length) return;

    const exportCredit = uniqueCredit.map((r) => ({
      [DATE_COL]: r.date,
      [NAME_COL]: r.name,
      Сума: r.amount,
      Джерело: "Надходження (Кредит)",
    }));

    const exportDebet = uniqueDebet.map((r) => ({
      [DATE_COL]: r.date,
      [NAME_COL]: r.name,
      Сума: r.amount,
      Джерело: "Реалізація (Дебет)",
    }));

    const wb = XLSX.utils.book_new();

    if (exportCredit.length) {
      const wsCredit = XLSX.utils.json_to_sheet(exportCredit);
      XLSX.utils.book_append_sheet(wb, wsCredit, "Надходження");
    }

    if (exportDebet.length) {
      const wsDebet = XLSX.utils.json_to_sheet(exportDebet);
      XLSX.utils.book_append_sheet(wb, wsDebet, "Реалізація");
    }

    XLSX.writeFile(wb, "result.xlsx");
  };

  const totalUnique = uniqueCredit.length + uniqueDebet.length;

  return (
    <div
      style={{
        maxWidth: 1100,
        margin: "20px auto",
        padding: 16,
        fontFamily: "sans-serif",
      }}
    >
      <h2>Порівняння приходу / розходу</h2>
      <div
        style={{
          display: "flex",
          gap: 16,
          marginBottom: 16,
          flexDirection: "column",
        }}
      >
        <label>
          Прихід (файл з Кредит){" "}
          <input
            type="file"
            accept=".xls,.xlsx"
            onChange={async (e) => setCredit(await getFile(e))}
          />
        </label>
        <label>
          Розхід (файл з Дебет){" "}
          <input
            type="file"
            accept=".xls,.xlsx"
            onChange={async (e) => setDebet(await getFile(e))}
          />
        </label>
      </div>

      {error && <p style={{ color: "red" }}>{error}</p>}

      {totalUnique > 0 && (
        <>
          <div style={{ marginBottom: 8 }}>
            <strong>Унікальних записів загалом:</strong> {totalUnique}
            <br />
            <span>
              З них надходжень: <b>{uniqueCredit.length}</b>, реалізацій:{" "}
              <b>{uniqueDebet.length}</b>
            </span>
          </div>
          <button onClick={handleExport} style={{ marginBottom: 16 }}>
            Експортувати result.xlsx (2 таблиці)
          </button>

          {uniqueCredit.length > 0 && (
            <>
              <h3>Надходження (унікальні Кредит)</h3>
              <table
                style={{
                  width: "100%",
                  borderCollapse: "collapse",
                  fontSize: 13,
                  marginBottom: 24,
                }}
              >
                <thead>
                  <tr>
                    <th style={{ border: "1px solid #ccc", padding: 4 }}>
                      Дата
                    </th>
                    <th style={{ border: "1px solid #ccc", padding: 4 }}>
                      Документ
                    </th>
                    <th style={{ border: "1px solid #ccc", padding: 4 }}>
                      Сума
                    </th>
                  </tr>
                </thead>
                <tbody>
                  {uniqueCredit.map((row, idx) => (
                    <tr key={idx}>
                      <td style={{ border: "1px solid #eee", padding: 4 }}>
                        {row.date}
                      </td>
                      <td style={{ border: "1px solid #eee", padding: 4 }}>
                        {row.name}
                      </td>
                      <td style={{ border: "1px solid #eee", padding: 4 }}>
                        {row.amount}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </>
          )}

          {uniqueDebet.length > 0 && (
            <>
              <h3>Реалізація (унікальні Дебет)</h3>
              <table
                style={{
                  width: "100%",
                  borderCollapse: "collapse",
                  fontSize: 13,
                }}
              >
                <thead>
                  <tr>
                    <th style={{ border: "1px solid #ccc", padding: 4 }}>
                      Дата
                    </th>
                    <th style={{ border: "1px solid #ccc", padding: 4 }}>
                      Документ
                    </th>
                    <th style={{ border: "1px solid #ccc", padding: 4 }}>
                      Сума
                    </th>
                  </tr>
                </thead>
                <tbody>
                  {uniqueDebet.map((row, idx) => (
                    <tr key={idx}>
                      <td style={{ border: "1px solid " + "#eee", padding: 4 }}>
                        {row.date}
                      </td>
                      <td style={{ border: "1px solid #eee", padding: 4 }}>
                        {row.name}
                      </td>
                      <td style={{ border: "1px solid #eee", padding: 4 }}>
                        {row.amount}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </>
          )}
        </>
      )}

      {(!credit || !debet) && !error && (
        <p>Завантаж обидва файли, щоб побачити унікальні суми.</p>
      )}

      {credit && debet && totalUnique === 0 && !error && (
        <p>Усі суми по датах взаємно покриті, унікальних записів нема.</p>
      )}
    </div>
  );
};

export default App;
