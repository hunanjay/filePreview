import React, { useState, useEffect, useRef } from 'react'
import { 
  FileText, 
  Image as ImageIcon, 
  FileBox, 
  Music, 
  Video, 
  Upload, 
  FileSpreadsheet, 
  Type,
  XCircle,
  FileSearch,
  CheckCircle2,
  Trash2,
  ExternalLink
} from 'lucide-react'
import { renderAsync } from 'docx-preview'
import * as XLSX from 'xlsx'
import LuckyExcel from 'luckyexcel'
import { motion, AnimatePresence } from 'framer-motion'

const LuckysheetViewer = ({ file }) => {
  const containerRef = useRef(null)
  
  useEffect(() => {
    if (!file || !containerRef.current) return
    
    // Clear existing content
    containerRef.current.innerHTML = ''
    const containerId = 'luckysheet-container-' + Math.random().toString(36).substr(2, 9)
    containerRef.current.id = containerId
    
    LuckyExcel.transformExcelToLucky(file, (exportJson) => {
      if (exportJson.sheets == null || exportJson.sheets.length === 0) {
        alert("无法解析该 Excel 文件，请检查文件格式。")
        return
      }

      // Initialize Luckysheet
      window.luckysheet.destroy() // Clear previous instances
      window.luckysheet.create({
        container: containerId,
        data: exportJson.sheets,
        title: exportJson.info.name,
        lang: 'zh',
        showinfobar: false,
        showtoolbar: true,
        showsheetbar: true,
        showstatisticBar: true,
        sheetFormulaBar: true,
        enableAddRow: false,
        enableAddBackTop: false,
      })
    })
    
    return () => {
      if (window.luckysheet) window.luckysheet.destroy()
    }
  }, [file])

  return <div ref={containerRef} style={{ width: '100%', height: '100%', minHeight: '600px' }} />
}

const FileViewer = ({ file }) => {
  const [content, setContent] = useState(null)
  const [loading, setLoading] = useState(false)
  const docxRef = useRef(null)

  useEffect(() => {
    if (!file) return
    setLoading(true)
    const type = file.type
    const name = file.name.toLowerCase()

    // 1. Image
    if (type.startsWith('image/')) {
      const url = URL.createObjectURL(file)
      setContent({ type: 'image', url })
      setLoading(false)
    } 
    // 2. Video / Audio
    else if (type.startsWith('video/')) {
      const url = URL.createObjectURL(file)
      setContent({ type: 'video', url })
      setLoading(false)
    } 
    else if (type.startsWith('audio/')) {
      const url = URL.createObjectURL(file)
      setContent({ type: 'audio', url })
      setLoading(false)
    }
    // 3. PDF
    else if (type === 'application/pdf') {
      const url = URL.createObjectURL(file)
      setContent({ type: 'pdf', url })
      setLoading(false)
    }
    // 4. Text / Plain (TXT, LOG, JS, PY, etc.)
    else if (type.startsWith('text/') || name.endsWith('.txt') || name.endsWith('.log') || name.endsWith('.md')) {
      const reader = new FileReader()
      reader.onload = (e) => {
        setContent({ type: 'text', data: e.target.result })
        setLoading(false)
      }
      reader.readAsText(file)
    }
    // 5. DOCX
    else if (name.endsWith('.docx')) {
      setContent({ type: 'docx', file })
      setLoading(false)
    }
    // 6. XLSX / XLS
    else if (name.endsWith('.xlsx') || name.endsWith('.xls')) {
      setContent({ type: 'xlsx', file })
      setLoading(false)
    }
    else {
      setContent({ type: 'unknown', name: file.name })
      setLoading(false)
    }

    return () => {
      if (content?.url) URL.revokeObjectURL(content.url)
    }
  }, [file])

  // Custom Effect for DOCX Rendering
  useEffect(() => {
    if (content?.type === 'docx' && docxRef.current) {
      docxRef.current.innerHTML = ''
      renderAsync(content.file, docxRef.current)
        .catch(err => console.error("Error rendering docx:", err))
    }
  }, [content])

  if (loading) return (
    <div className="preview-loading">
      <div className="spinner"></div>
      <p>正在生成预览...</p>
    </div>
  )

  if (!content) return (
    <div className="preview-placeholder">
       <FileSearch size={64} opacity={0.3} />
       <p>选择一个文件进行预览</p>
    </div>
  )

  switch (content.type) {
    case 'image':
      return <img src={content.url} className="preview-image" alt="preview" />
    case 'video':
      return <video controls src={content.url} className="preview-video" />
    case 'audio':
      return (
        <div className="audio-container">
          <Music size={48} className="audio-icon" />
          <audio controls src={content.url} />
        </div>
      )
    case 'pdf':
      return <iframe src={content.url} className="preview-pdf" title="pdf-viewer" />
    case 'text':
      return <pre className="preview-text">{content.data}</pre>
    case 'docx':
      return <div ref={docxRef} className="preview-docx" />
    case 'xlsx':
      return <LuckysheetViewer file={content.file} />
    default:
      return (
        <div className="preview-unsupported">
          <XCircle size={48} color="#ef4444" />
          <p>不支持的文件预览: {content.name}</p>
        </div>
      )
  }
}

export default function App() {
  const [selectedFile, setSelectedFile] = useState(null)
  const [history, setHistory] = useState([])
  const fileInputRef = useRef(null)

  const handleFileUpload = (e) => {
    const file = e.target.files[0]
    if (file) {
      setSelectedFile(file)
      // Add to history if not exists
      if (!history.find(f => f.name === file.name && f.size === file.size)) {
        setHistory(prev => [file, ...prev].slice(0, 5)) // Keep last 5
      }
    }
  }

  const getIcon = (file) => {
    const name = file.name.toLowerCase()
    const type = file.type
    if (type.startsWith('image/')) return <ImageIcon size={20} className="text-blue-400" />
    if (type.startsWith('video/')) return <Video size={20} className="text-purple-400" />
    if (type.startsWith('audio/')) return <Music size={20} className="text-pink-400" />
    if (name.endsWith('.docx')) return <FileText size={20} className="text-cyan-400" />
    if (name.endsWith('.xlsx')) return <FileSpreadsheet size={20} className="text-emerald-400" />
    if (type === 'application/pdf') return <FileBox size={20} className="text-red-400" />
    return <Type size={20} className="text-gray-400" />
  }

  const formatSize = (bytes) => {
    if (bytes === 0) return '0 B'
    const k = 1024
    const sizes = ['B', 'KB', 'MB', 'GB']
    const i = Math.floor(Math.log(bytes) / Math.log(k))
    return parseFloat((bytes / Math.pow(k, i)).toFixed(1)) + ' ' + sizes[i]
  }

  return (
    <div className="app-container">
      {/* Sidebar */}
      <aside className="sidebar glass">
        <div className="sidebar-header">
          <div className="logo">
            <div className="logo-icon">AG</div>
            <span>FilePreview</span>
          </div>
        </div>

        <div className="upload-section">
          <input 
            type="file" 
            ref={fileInputRef} 
            onChange={handleFileUpload} 
            style={{ display: 'none' }} 
            accept=".png,.jpg,.jpeg,.gif,.pdf,.docx,.xlsx,.xls,.txt,.md,.mp4,.mp3,.webmv"
          />
          <button className="button-primary w-full" onClick={() => fileInputRef.current?.click()}>
            <Upload size={18} />
            上传文件
          </button>
        </div>

        <div className="history-section">
          <h3>最近文件</h3>
          <div className="history-list">
            <AnimatePresence>
              {history.length > 0 ? history.map((file, idx) => (
                <motion.div 
                  initial={{ opacity: 0, x: -10 }}
                  animate={{ opacity: 1, x: 0 }}
                  exit={{ opacity: 0, x: 10 }}
                  key={idx} 
                  className={`history-item glass-card ${selectedFile?.name === file.name ? 'active' : ''}`}
                  onClick={() => setSelectedFile(file)}
                >
                  <div className="item-icon">{getIcon(file)}</div>
                  <div className="item-info">
                    <span className="name">{file.name}</span>
                    <span className="size">{formatSize(file.size)}</span>
                  </div>
                  {selectedFile?.name === file.name && <CheckCircle2 size={14} className="status-icon" />}
                </motion.div>
              )) : (
                <div className="empty-state">尚未上传文件</div>
              )}
            </AnimatePresence>
          </div>
        </div>

        {history.length > 0 && (
          <button className="clear-button" onClick={() => {setHistory([]); setSelectedFile(null)}}>
            <Trash2 size={14} /> 清空历史
          </button>
        )}
      </aside>

      {/* Main Preview Area */}
      <main className="main-content">
        <header className="main-header glass">
          {selectedFile ? (
            <div className="file-detail-header">
              <div className="header-icon">{getIcon(selectedFile)}</div>
              <div className="header-text">
                <h1>{selectedFile.name}</h1>
                <p>{selectedFile.type || '未知类型'} • {formatSize(selectedFile.size)}</p>
              </div>
              <div className="header-actions">
                <button className="button-icon" title="外部打开">
                  <ExternalLink size={18} />
                </button>
              </div>
            </div>
          ) : (
            <div className="file-detail-header">
              <h1>文件预览面板</h1>
              <p>请上传或选择文件</p>
            </div>
          )}
        </header>

        <div className="preview-viewport glass">
          <FileViewer file={selectedFile} />
        </div>
      </main>

      {/* Background Decor */}
      <div className="bg-gradient-blob blob-1"></div>
      <div className="bg-gradient-blob blob-2"></div>
    </div>
  )
}
