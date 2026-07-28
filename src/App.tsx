import { useCallback, useRef, useState } from "react";
import {
  CheckCircle2,
  Download,
  FileSpreadsheet,
  LoaderCircle,
  ShieldCheck,
  UploadCloud,
} from "lucide-react";
import { buildRosterWorkbook } from "./roster";

function downloadBlob(blob: Blob, fileName: string) {
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = fileName;
  document.body.appendChild(link);
  link.click();
  link.remove();
  URL.revokeObjectURL(url);
}

export default function App() {
  const inputRef = useRef<HTMLInputElement>(null);
  const [file, setFile] = useState<File | null>(null);
  const [dragging, setDragging] = useState(false);
  const [processing, setProcessing] = useState(false);
  const [message, setMessage] = useState("");
  const [error, setError] = useState("");

  const chooseFile = useCallback((selected?: File) => {
    if (!selected) return;
    if (!selected.name.toLowerCase().endsWith(".xlsx")) {
      setFile(null);
      setMessage("");
      setError("Excelファイル（.xlsx）を選んでください。");
      return;
    }
    setFile(selected);
    setMessage("");
    setError("");
  }, []);

  const generate = async () => {
    if (!file || processing) return;
    setProcessing(true);
    setMessage("");
    setError("");
    try {
      const result = await buildRosterWorkbook(await file.arrayBuffer(), file.name);
      const buffer = await result.workbook.xlsx.writeBuffer();
      downloadBlob(
        new Blob([buffer], {
          type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        }),
        result.outputFileName,
      );
      setMessage(
        `${result.parsed.entries.length}名分の名簿を作成しました。ダウンロードをご確認ください。`,
      );
    } catch (cause) {
      setError(
        cause instanceof Error
          ? cause.message
          : "名簿を作成できませんでした。Excelの内容をご確認ください。",
      );
    } finally {
      setProcessing(false);
    }
  };

  return (
    <div className="app-shell">
      <header className="hero">
        <div className="hero-mark">
          <FileSpreadsheet size={30} strokeWidth={2.2} />
        </div>
        <div>
          <p className="eyebrow">認定向山こども園</p>
          <h1>トムテン給食名簿 自動作成</h1>
          <p className="hero-copy">
            申込者リストのExcelを選ぶだけで、印刷用の給食名簿を作成します。
          </p>
        </div>
      </header>

      <main>
        <section className="panel">
          <div className="step-heading">
            <span>1</span>
            <div>
              <h2>Excelファイルを選択</h2>
              <p>「トムテン給食_申込者リスト」のExcelを選んでください。</p>
            </div>
          </div>

          <button
            className={`drop-zone ${dragging ? "is-dragging" : ""} ${
              file ? "has-file" : ""
            }`}
            type="button"
            onClick={() => inputRef.current?.click()}
            onDragOver={(event) => {
              event.preventDefault();
              setDragging(true);
            }}
            onDragLeave={() => setDragging(false)}
            onDrop={(event) => {
              event.preventDefault();
              setDragging(false);
              chooseFile(event.dataTransfer.files[0]);
            }}
          >
            {file ? (
              <>
                <CheckCircle2 size={34} />
                <strong>{file.name}</strong>
                <span>選択済みです。クリックすると変更できます。</span>
              </>
            ) : (
              <>
                <UploadCloud size={38} />
                <strong>ここにExcelをドロップ</strong>
                <span>またはクリックしてファイルを選択</span>
              </>
            )}
          </button>
          <input
            ref={inputRef}
            className="file-input"
            type="file"
            accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            onChange={(event) => chooseFile(event.target.files?.[0])}
          />
        </section>

        <section className="panel">
          <div className="step-heading">
            <span>2</span>
            <div>
              <h2>名簿を作成</h2>
              <p>
                ふわふわ・モモ・年少・年中・年長の5シートで作成します。
              </p>
            </div>
          </div>

          <button
            className="generate-button"
            type="button"
            disabled={!file || processing}
            onClick={generate}
          >
            {processing ? (
              <>
                <LoaderCircle className="spin" size={22} />
                作成しています…
              </>
            ) : (
              <>
                <Download size={22} />
                Excel名簿を作成・ダウンロード
              </>
            )}
          </button>

          {message && <p className="status success">{message}</p>}
          {error && <p className="status error">{error}</p>}
        </section>

        <aside className="privacy-note">
          <ShieldCheck size={20} />
          <p>
            Excelの内容は端末内で処理されます。園児情報が外部へ送信されることはありません。
          </p>
        </aside>
      </main>

      <footer>トムテン給食名簿 自動作成</footer>
    </div>
  );
}
