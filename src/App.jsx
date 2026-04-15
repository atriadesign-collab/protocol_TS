import { useState } from 'react';
import JSZip from 'jszip';
import { saveAs } from 'file-saver';
import {
  extractEsList,
  generateSingleEs,
  openEsPrintWindow,
  safeFilename,
} from './processor.js';

export default function App() {
  const [fileName, setFileName] = useState('');
  const [fileBuffer, setFileBuffer] = useState(null);
  const [esList, setEsList] = useState([]);
  const [error, setError] = useState('');
  const [busy, setBusy] = useState(false);

  async function handleFile(e) {
    const file = e.target.files?.[0];
    if (!file) return;
    setError('');
    setBusy(true);
    try {
      const buf = await file.arrayBuffer();
      const list = await extractEsList(buf);
      if (!list.length) throw new Error('Не са открити етажни собствености.');
      setFileBuffer(buf);
      setFileName(file.name);
      setEsList(list);
    } catch (err) {
      setError(err.message || String(err));
      setEsList([]);
      setFileBuffer(null);
    } finally {
      setBusy(false);
    }
  }

  async function downloadOne(es) {
    setBusy(true);
    try {
      const blob = await generateSingleEs(fileBuffer, es.street, es.entrance);
      const name = safeFilename(
        `Протокол-Заявка - бл.${es.street} вх.${es.entrance}.xlsx`
      );
      saveAs(blob, name);
    } catch (err) {
      setError(err.message || String(err));
    } finally {
      setBusy(false);
    }
  }

  async function downloadAll() {
    setBusy(true);
    try {
      const zip = new JSZip();
      for (const es of esList) {
        const blob = await generateSingleEs(fileBuffer, es.street, es.entrance);
        const name = safeFilename(
          `Протокол-Заявка - бл.${es.street} вх.${es.entrance}.xlsx`
        );
        zip.file(name, blob);
      }
      const zipBlob = await zip.generateAsync({ type: 'blob' });
      saveAs(zipBlob, 'Протоколи-Заявки.zip');
    } catch (err) {
      setError(err.message || String(err));
    } finally {
      setBusy(false);
    }
  }

  async function openPdf(es) {
    setBusy(true);
    try {
      await openEsPrintWindow(fileBuffer, es.street, es.entrance);
    } catch (err) {
      setError(err.message || String(err));
    } finally {
      setBusy(false);
    }
  }

  function reset() {
    setFileBuffer(null);
    setFileName('');
    setEsList([]);
    setError('');
  }

  return (
    <>
      <header>
        <h1>📄 Протокол-Заявка Генератор</h1>
        <div className="sub">RME разпределители — Template 1</div>
      </header>
      <main>
        {esList.length === 0 ? (
          <div className="card">
            <h2>Качване на общ Flexbill файл</h2>
            <p className="muted">
              Изберете Excel файл (.xlsx). Приложението ще извлече списъка с
              етажни собствености и ще позволи да генерирате файлове за една
              или всички.
            </p>
            {error && <div className="error">{error}</div>}
            <div className="dropzone">
              <input
                type="file"
                accept=".xlsx,.xls"
                onChange={handleFile}
                disabled={busy}
              />
              {busy && <div className="muted">Анализиране...</div>}
            </div>
          </div>
        ) : (
          <div className="card">
            <div className="toolbar">
              <div>
                <h2 style={{ marginBottom: 4 }}>Открити етажни собствености</h2>
                <div className="muted">
                  от <strong>{fileName}</strong> — общо {esList.length}
                </div>
              </div>
              <div className="actions">
                <button className="btn secondary" onClick={reset} disabled={busy}>
                  ⟵ Нов файл
                </button>
                <button className="btn" onClick={downloadAll} disabled={busy}>
                  📦 Всички XLSX (ZIP)
                </button>
              </div>
            </div>
            {error && <div className="error">{error}</div>}
            <table>
              <thead>
                <tr>
                  <th>Адрес</th>
                  <th>Ул. №</th>
                  <th>Вход</th>
                  <th>Абонати</th>
                  <th></th>
                </tr>
              </thead>
              <tbody>
                {esList.map((es, i) => (
                  <tr key={i}>
                    <td>{es.address}</td>
                    <td>{es.street}</td>
                    <td>{es.entrance}</td>
                    <td>{es.rows.length}</td>
                    <td style={{ textAlign: 'right', whiteSpace: 'nowrap' }}>
                      <button
                        className="btn"
                        onClick={() => downloadOne(es)}
                        disabled={busy}
                      >
                        ⬇️ XLSX
                      </button>
                      {' '}
                      <button
                        className="btn"
                        onClick={() => openPdf(es)}
                        disabled={busy}
                      >
                        🖨 PDF
                      </button>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
            {busy && <div className="muted" style={{ marginTop: 12 }}>Обработка...</div>}
          </div>
        )}
      </main>
    </>
  );
}
