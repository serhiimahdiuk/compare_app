import React, { useState } from "react";
import * as XLSX from "xlsx";

type AnyRow = Record<string, any>;

function cellMatches(cell: any, target: string) {
  const s = String(cell ?? "")
    .replace(/\s+/g, " ")
    .trim()
    .toLowerCase();
  return s.includes(target.toLowerCase());
}

const App: React.FC = () => {
  const [debet, setDebet] = useState<AnyRow[]>();
  const [credit, setCredit] = useState<AnyRow[]>();
  const [error, setError] = useState<string | null>(null);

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

      let dbg = `Всього рядків у файлі: ${aoa.length}\n`;
      dbg += `startIndex (рядок з "Дата"): ${startIndex}\n`;
      dbg += `endIndex (рядок з "Сальдо кінцеве"): ${endIndex}\n`;

      // Якщо "Дата" не знайдено — пробуємо ще раз по першому стовпчику
      if (startIndex === -1) {
        const altStart = aoa.findIndex(
          (row) => cellMatches(row[0], "дата") // припущення, що в першій колонці
        );
        dbg += `altStartIndex по першій колонці: ${altStart}\n`;
        startIndex = altStart;
      }

      // Якщо не знайшли кінець — беремо до кінця таблиці
      if (endIndex === -1) {
        endIndex = aoa.length;
        dbg += "endIndex не знайдено, використовую до кінця файлу.\n";
      }

      // Якщо щось зовсім не так
      if (startIndex === -1 || endIndex <= startIndex) {
        setError(
          'Не вдалось коректно знайти блок між "Дата" і "Сальдо кінцеве".'
        );

        return;
      }

      const headerRow = aoa[startIndex].slice(0, 6);
      const dataRows = aoa.slice(startIndex + 2, endIndex - 1);

      console.log("Header Row:", headerRow);

      dbg += `headerRow (#${startIndex}): ${JSON.stringify(headerRow)}\n`;
      dbg += `Кількість рядків у вирізаному блоці: ${dataRows.length}\n`;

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

  return (
    <div
      style={{
        maxWidth: 1100,
        margin: "20px auto",
        padding: 16,
        fontFamily: "sans-serif",
      }}
    >
      <h2>Завантажте Excel файл (.xls або .xlsx)</h2>
      <div
        style={{
          display: "flex",
          gap: 16,
          marginBottom: 16,
          flexDirection: "column",
        }}
      >
        <label>
          Прихід{" "}
          <input
            type="file"
            accept=".xls,.xlsx"
            onChange={async (e) => setCredit(await getFile(e))}
          />
        </label>
        <label>
          Розхід{" "}
          <input
            type="file"
            accept=".xls,.xlsx"
            onChange={async (e) => setDebet(await getFile(e))}
          />
        </label>
      </div>

      {error && <p style={{ color: "red" }}>{error}</p>}
    </div>
  );
};

export default App;
