import { useEffect, useRef, useState } from 'react'
import './index.css'

const API_BASE_URL = (import.meta.env.VITE_API_BASE_URL || '').replace(/\/$/, '')

function apiUrl(path) {
  return `${API_BASE_URL}${path}`
}

function formatFileSize(bytes) {
  if (bytes < 1024 * 1024) {
    return `${Math.max(1, Math.round(bytes / 1024))} КБ`
  }
  return `${(bytes / (1024 * 1024)).toFixed(1)} МБ`
}

function App() {
  const [file, setFile] = useState(null)
  const [generatePdf, setGeneratePdf] = useState(false)
  const [isDragging, setIsDragging] = useState(false)
  const [status, setStatus] = useState('idle')
  const [result, setResult] = useState(null)
  const [errorMessage, setErrorMessage] = useState('')
  const [capabilities, setCapabilities] = useState(null)
  const [serviceOnline, setServiceOnline] = useState(null)
  const fileInputRef = useRef(null)
  const requestControllerRef = useRef(null)

  useEffect(() => {
    const controller = new AbortController()

    fetch(apiUrl('/api/health'), { signal: controller.signal })
      .then(async (response) => {
        if (!response.ok) throw new Error('Health check failed')
        return response.json()
      })
      .then((data) => {
        setCapabilities(data)
        setServiceOnline(true)
      })
      .catch((error) => {
        if (error.name !== 'AbortError') setServiceOnline(false)
      })

    return () => controller.abort()
  }, [])

  const pdfAvailable = capabilities?.pdf_available === true
  const maxUploadMb = capabilities?.max_upload_mb || 25
  const serviceLabel = serviceOnline === null
    ? 'Проверка сервиса'
    : serviceOnline
      ? 'Сервис доступен'
      : 'Нет соединения'

  const selectFile = (selectedFile) => {
    if (!selectedFile?.name.toLowerCase().endsWith('.docx')) {
      setFile(null)
      setStatus('error')
      setErrorMessage('Выберите документ в формате .docx')
      return
    }
    if (selectedFile.size > maxUploadMb * 1024 * 1024) {
      setFile(null)
      setStatus('error')
      setErrorMessage(`Размер файла не должен превышать ${maxUploadMb} МБ`)
      return
    }

    setFile(selectedFile)
    setStatus('idle')
    setResult(null)
    setErrorMessage('')
  }

  const reset = () => {
    setFile(null)
    setStatus('idle')
    setResult(null)
    setErrorMessage('')
    setIsDragging(false)
    if (fileInputRef.current) fileInputRef.current.value = ''
  }

  const submit = async () => {
    if (!file || status === 'processing') return

    const controller = new AbortController()
    requestControllerRef.current = controller
    const formData = new FormData()
    formData.append('file', file)
    formData.append('generate_pdf', String(generatePdf && pdfAvailable))

    setStatus('processing')
    setResult(null)
    setErrorMessage('')

    try {
      const response = await fetch(apiUrl('/api/upload'), {
        method: 'POST',
        body: formData,
        signal: controller.signal,
      })
      const data = await response.json().catch(() => ({}))
      if (!response.ok) {
        throw new Error(data.error || 'Сервис не смог обработать документ')
      }

      setResult(data)
      setStatus('done')
      setServiceOnline(true)
    } catch (error) {
      setStatus('error')
      setErrorMessage(
        error.name === 'AbortError' ? 'Обработка отменена' : error.message,
      )
      if (error.name !== 'AbortError' && error instanceof TypeError) {
        setServiceOnline(false)
      }
    } finally {
      requestControllerRef.current = null
    }
  }

  const cancelRequest = () => {
    requestControllerRef.current?.abort()
  }

  const handleDrop = (event) => {
    event.preventDefault()
    setIsDragging(false)
    selectFile(event.dataTransfer.files?.[0])
  }

  return (
    <div className="app-shell">
      <header className="topbar">
        <div className="topbar-inner">
          <div className="brand" aria-label="ГОСТ Формат">
            <img src="/favicon.svg" alt="" className="brand-mark" />
            <div>
              <strong>ГОСТ Формат</strong>
              <span>Академические документы</span>
            </div>
          </div>
          <div
            className={`service-state ${serviceOnline === false ? 'offline' : ''}`}
            aria-label={serviceLabel}
            title={serviceLabel}
          >
            <span className="status-dot" aria-hidden="true" />
            <span className="service-label">{serviceLabel}</span>
          </div>
        </div>
      </header>

      <main className="workspace">
        <aside className="settings-panel" aria-labelledby="settings-title">
          <div>
            <p className="eyebrow">Профиль документа</p>
            <h1 id="settings-title">Форматирование ВКР</h1>
          </div>

          <dl className="document-specs">
            <div>
              <dt>Стандарт</dt>
              <dd>ГОСТ 7.32-2017</dd>
            </div>
            <div>
              <dt>Формат</dt>
              <dd>Microsoft Word (.docx)</dd>
            </div>
            <div>
              <dt>Ограничение</dt>
              <dd>до {maxUploadMb} МБ</dd>
            </div>
          </dl>

          <label className={`pdf-option ${!pdfAvailable ? 'disabled' : ''}`}>
            <input
              type="checkbox"
              checked={generatePdf && pdfAvailable}
              disabled={!pdfAvailable || status === 'processing'}
              onChange={(event) => setGeneratePdf(event.target.checked)}
            />
            <span className="check-control" aria-hidden="true" />
            <span>
              <strong>Дополнительно PDF</strong>
              <small>{pdfAvailable ? 'Конвертер подключён' : 'Конвертер недоступен'}</small>
            </span>
          </label>
        </aside>

        <section className="formatter-panel" aria-labelledby="document-title">
          <div className="panel-heading">
            <div>
              <p className="eyebrow">Исходный файл</p>
              <h2 id="document-title">Документ</h2>
            </div>
            {file && status !== 'processing' && (
              <button
                type="button"
                className="icon-button"
                onClick={reset}
                aria-label="Удалить выбранный файл"
                title="Удалить выбранный файл"
              >
                ×
              </button>
            )}
          </div>

          {status === 'done' ? (
            <ResultView result={result} onReset={reset} />
          ) : status === 'processing' ? (
            <div className="processing-state" aria-live="polite">
              <div className="processing-document" aria-hidden="true">
                <span>DOCX</span>
              </div>
              <h3>Форматирование документа</h3>
              <div className="indeterminate-progress" role="progressbar">
                <span />
              </div>
              <button type="button" className="text-button" onClick={cancelRequest}>
                Отменить
              </button>
            </div>
          ) : (
            <>
              <input
                ref={fileInputRef}
                className="visually-hidden"
                type="file"
                accept=".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                onClick={(event) => { event.currentTarget.value = '' }}
                onChange={(event) => selectFile(event.target.files?.[0])}
                tabIndex={-1}
              />
              <button
                type="button"
                className={`upload-zone ${isDragging ? 'dragging' : ''} ${file ? 'has-file' : ''}`}
                onClick={() => fileInputRef.current?.click()}
                onDragEnter={(event) => {
                  event.preventDefault()
                  setIsDragging(true)
                }}
                onDragLeave={(event) => {
                  event.preventDefault()
                  setIsDragging(false)
                }}
                onDragOver={(event) => event.preventDefault()}
                onDrop={handleDrop}
              >
                <span className="file-badge" aria-hidden="true">DOCX</span>
                {file ? (
                  <span className="file-details">
                    <strong>{file.name}</strong>
                    <small>{formatFileSize(file.size)}</small>
                  </span>
                ) : (
                  <span className="file-details">
                    <strong>Выбрать документ</strong>
                    <small>Файл .docx</small>
                  </span>
                )}
                <span className="upload-action" aria-hidden="true">↑</span>
              </button>

              {status === 'error' && (
                <div className="message error-message" role="alert">
                  <span aria-hidden="true">!</span>
                  {errorMessage}
                </div>
              )}

              <button
                type="button"
                className="primary-button"
                onClick={submit}
                disabled={!file || serviceOnline === false}
              >
                <span>Начать форматирование</span>
                <span aria-hidden="true">→</span>
              </button>
            </>
          )}
        </section>
      </main>

      <footer className="page-footer">
        <span>ГОСТ 7.32-2017</span>
        <span>
          Файлы удаляются автоматически через{' '}
          {capabilities?.output_ttl_hours
            ? `${capabilities.output_ttl_hours} ч.`
            : 'ограниченное время'}
        </span>
      </footer>
    </div>
  )
}

function ResultView({ result, onReset }) {
  const report = result?.report || {}
  const warnings = result?.warnings || []

  return (
    <div className="result-view" aria-live="polite">
      <div className="success-heading">
        <span className="success-mark" aria-hidden="true">✓</span>
        <div>
          <h3>Документ готов</h3>
          <p>Форматирование завершено</p>
        </div>
      </div>

      <dl className="result-stats">
        <div>
          <dt>Абзацы</dt>
          <dd>{report.paragraphs ?? '—'}</dd>
        </div>
        <div>
          <dt>Таблицы</dt>
          <dd>{report.tables ?? '—'}</dd>
        </div>
        <div>
          <dt>Стили</dt>
          <dd>{report.created_styles ?? '—'}</dd>
        </div>
      </dl>

      {warnings.map((warning) => (
        <div className="message warning-message" key={warning}>
          <span aria-hidden="true">!</span>
          {warning}
        </div>
      ))}

      <div className="download-actions">
        {result?.docx_url && (
          <a className="download-button docx" href={apiUrl(result.docx_url)}>
            <span aria-hidden="true">↓</span>
            Скачать DOCX
          </a>
        )}
        {result?.pdf_url && (
          <a className="download-button pdf" href={apiUrl(result.pdf_url)}>
            <span aria-hidden="true">↓</span>
            Скачать PDF
          </a>
        )}
      </div>

      <button type="button" className="secondary-button" onClick={onReset}>
        Другой документ
      </button>
    </div>
  )
}

export default App
