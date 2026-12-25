<script setup>
import { computed, onMounted, reactive, ref } from 'vue'
import FileRow from './components/FileRow.vue'

const OFFICE_EXTS = ['doc', 'docx', 'xls', 'xlsx', 'ppt', 'pptx']
const MAX_MB = 100

const files = ref([])
const dpi = ref(150)
const pptxMode = ref('auto')
const dragging = ref(false)
const busy = ref(false)
const health = reactive({ online: false, version: '', office: '', engines: null, builtin: false })
const engineTest = reactive({ running: false, ok: false, text: '' })
const folderState = reactive({ running: false, ok: false, text: '' })
const detail = ref('')
const fileInput = ref(null)
let seq = 0

const doneCount = computed(() => files.value.filter((f) => f.status === 'done').length)
const totalCount = computed(() => files.value.length)
const progress = computed(() =>
  totalCount.value ? Math.round((doneCount.value / totalCount.value) * 100) : 0
)
const canConvert = computed(
  () => !busy.value && files.value.some((f) => f.status !== 'done')
)
const engineText = computed(() => {
  const engines = health.engines
  if (!engines) return '检测中'
  if (engines.libreoffice && engines.libreoffice.found) return 'LibreOffice 就绪'
  if (engines.wps && engines.wps.available) return 'WPS / Office 就绪'
  if (health.builtin) return '内置渲染器兜底'
  return '未检测到可用引擎'
})

function extOf(name) {
  const parts = name.split('.')
  return parts.length > 1 ? parts.pop().toLowerCase() : ''
}

function addFiles(list) {
  for (const file of list) {
    const ext = extOf(file.name)
    if (ext !== 'pdf' && !OFFICE_EXTS.includes(ext)) continue
    if (file.size > MAX_MB * 1024 * 1024) {
      files.value.push({
        id: ++seq,
        file,
        name: file.name,
        size: file.size,
        ext,
        target: 'pdf',
        status: 'failed',
        message: `超过 ${MAX_MB} MB 上限`,
        jobId: '',
        output: null
      })
      continue
    }
    files.value.push({
      id: ++seq,
      file,
      name: file.name,
      size: file.size,
      ext,
      target: ext === 'pdf' ? 'png' : 'pdf',
      status: 'idle',
      message: '',
      jobId: '',
      output: null
    })
  }
}

function pickFiles() {
  fileInput.value?.click()
}

function onPick(event) {
  addFiles(event.target.files)
  event.target.value = ''
}

function onDrop(event) {
  dragging.value = false
  addFiles(event.dataTransfer.files)
}

function removeFile(id) {
  files.value = files.value.filter((f) => f.id !== id)
}

function clearAll() {
  if (busy.value) return
  files.value = []
}

function resetItem(id) {
  const item = files.value.find((f) => f.id === id)
  if (!item) return
  item.status = 'idle'
  item.message = ''
  item.jobId = ''
  item.output = null
}

async function checkHealth() {
  try {
    const res = await fetch('/api/health')
    const data = await res.json()
    health.online = Boolean(data.ok)
    health.version = data.version || ''
    health.office = data.office_cli || (data.office_com ? 'WPS / Office' : '未检测到')
    health.engines = data.engines || null
    health.builtin = Boolean(data.builtin)
  } catch {
    health.online = false
    health.version = ''
    health.office = ''
    health.engines = null
    health.builtin = false
  }
}

async function testEngine() {
  if (engineTest.running) return
  engineTest.running = true
  engineTest.text = ''
  try {
    const res = await fetch('/api/engines/test', { method: 'POST' })
    const data = await res.json()
    engineTest.ok = Boolean(data.ok)
    engineTest.text = data.ok
      ? `${data.engine} 可用，耗时 ${data.elapsed} 秒`
      : data.message || '引擎不可用'
  } catch (err) {
    engineTest.ok = false
    engineTest.text = err.message || String(err)
  } finally {
    engineTest.running = false
  }
}

async function openOutputFolder() {
  if (folderState.running) return
  folderState.running = true
  folderState.text = ''
  try {
    const last = [...files.value].reverse().find((f) => f.status === 'done' && f.jobId)
    const res = await fetch('/api/folders/open', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(last ? { job_id: last.jobId } : {})
    })
    const data = await res.json()
    if (!res.ok) throw new Error(data.detail || '打开失败')
    folderState.ok = Boolean(data.ok)
    folderState.text = data.ok
      ? '已在文件管理器打开'
      : data.message || '打不开，请手动到输出目录查看'
  } catch (err) {
    folderState.ok = false
    folderState.text = err.message || String(err)
  } finally {
    folderState.running = false
  }
}

async function copyDetail() {
  try {
    await navigator.clipboard.writeText(detail.value)
  } catch {
    /* 剪贴板不可用时保持弹窗，手动选中即可 */
  }
}

async function submitJob(item) {
  const form = new FormData()
  form.append('file', item.file)
  form.append('target', item.target)
  form.append('dpi', String(dpi.value))
  form.append('pptx_mode', pptxMode.value)
  const res = await fetch('/api/jobs', { method: 'POST', body: form })
  const data = await res.json()
  if (!res.ok) throw new Error(data.detail || '提交失败')
  return data.job_id
}

async function waitJob(id) {
  for (let i = 0; i < 1200; i += 1) {
    const res = await fetch(`/api/jobs/${id}`)
    if (!res.ok) throw new Error('查询任务状态失败')
    const job = await res.json()
    if (job.status === 'succeeded' || job.status === 'failed') return job
    await new Promise((resolve) => setTimeout(resolve, 500))
  }
  throw new Error('等待转换超时')
}

async function convertAll() {
  if (!canConvert.value) return
  busy.value = true
  for (const item of files.value) {
    if (item.status === 'done' || item.status === 'failed') continue
    item.status = 'queued'
    item.message = ''
    try {
      item.status = 'running'
      const id = await submitJob(item)
      item.jobId = id
      const job = await waitJob(id)
      if (job.status === 'failed') {
        item.status = 'failed'
        item.message = job.message || '转换失败'
      } else {
        item.status = 'done'
        item.output = job.files[0] || null
      }
    } catch (err) {
      item.status = 'failed'
      item.message = err.message || String(err)
    }
  }
  busy.value = false
}

function downloadAll() {
  for (const item of files.value) {
    if (!item.jobId || !item.output) continue
    const link = document.createElement('a')
    const name = encodeURIComponent(item.output.name)
    link.href = `/api/jobs/${item.jobId}/download?name=${name}`
    link.download = item.output.name
    document.body.appendChild(link)
    link.click()
    document.body.removeChild(link)
  }
}

onMounted(checkHealth)
</script>

<template>
  <div class="app">
    <header class="topbar">
      <div class="brand">
        <div class="logo">PDF</div>
        <div>
          <h1>PDF 转换工具</h1>
          <p>PDF 与图片、Word、Excel、PPT 双向转换</p>
        </div>
      </div>
      <div class="server">
        <span class="dot" :class="health.online ? 'ok' : 'bad'"></span>
        <span v-if="health.online">服务正常 · v{{ health.version }}</span>
        <span v-else>服务未连接</span>
        <button class="btn ghost" type="button" @click="checkHealth">重新检测</button>
      </div>
    </header>

    <section
      class="panel drop"
      :class="{ dragging }"
      @dragover.prevent="dragging = true"
      @dragleave.prevent="dragging = false"
      @drop.prevent="onDrop"
      @click="pickFiles"
    >
      <h2>把文件拖到这里，或点击选择</h2>
      <p>PDF 可转成图片、Word、Excel、PPT；Word / Excel / PPT 可转成 PDF</p>
      <span class="hint">支持一次选多个文件，单个文件不超过 {{ MAX_MB }} MB</span>
      <input
        ref="fileInput"
        type="file"
        multiple
        accept=".pdf,.doc,.docx,.xls,.xlsx,.ppt,.pptx"
        hidden
        @change="onPick"
      />
    </section>

    <section class="panel settings">
      <label for="dpi">图片与 PPT 分辨率</label>
      <input id="dpi" v-model.number="dpi" type="range" min="72" max="600" step="6" />
      <span class="value">{{ dpi }} DPI</span>
      <label for="pptx">PPT 输出</label>
      <select id="pptx" v-model="pptxMode">
        <option value="auto">自动</option>
        <option value="text">可编辑文字</option>
        <option value="image">整页图片</option>
      </select>
      <span class="spacer"></span>
      <button class="btn primary" type="button" :disabled="!canConvert" @click="convertAll">
        {{ busy ? '转换中…' : '开始转换' }}
      </button>
      <button class="btn" type="button" :disabled="busy || !doneCount" @click="downloadAll">
        下载全部
      </button>
      <button class="btn" type="button" :disabled="folderState.running" @click="openOutputFolder">
        {{ folderState.running ? '打开中…' : '打开输出文件夹' }}
      </button>
      <span v-if="folderState.text" class="engine-result" :class="folderState.ok ? 'ok' : 'bad'">
        {{ folderState.text }}
      </span>
      <button class="btn" type="button" :disabled="busy || !files.length" @click="clearAll">
        清空列表
      </button>
    </section>

    <section class="panel list">
      <div class="list-head">
        <span>待转换文件</span>
        <span v-if="totalCount">{{ doneCount }} / {{ totalCount }} 已完成</span>
        <span v-else>还没有添加文件</span>
      </div>
      <div v-if="!files.length" class="empty">
        添加 PDF 或 Office 文件后，逐个选择目标格式，点「开始转换」
      </div>
      <div v-else class="list-body">
        <FileRow
          v-for="item in files"
          :key="item.id"
          :item="item"
          @remove="removeFile"
          @reset="resetItem"
          @detail="detail = $event"
        />
      </div>
    </section>

    <footer class="footer">
      <div class="progress"><i :style="{ width: progress + '%' }"></i></div>
      <div class="engine">
        <span>Office 转 PDF：{{ engineText }}</span>
        <button class="btn ghost" type="button" :disabled="engineTest.running" @click="testEngine">
          {{ engineTest.running ? '检测中…' : '测试引擎' }}
        </button>
        <span v-if="engineTest.text" class="engine-result" :class="engineTest.ok ? 'ok' : 'bad'">
          {{ engineTest.text }}
        </span>
      </div>
      <span>多页 PDF 转图片会自动打包成 zip</span>
    </footer>

    <div v-if="detail" class="modal-backdrop" @click.self="detail = ''">
      <div class="modal">
        <h3>错误详情</h3>
        <pre>{{ detail }}</pre>
        <div class="modal-actions">
          <button class="btn" type="button" @click="copyDetail">复制</button>
          <button class="btn primary" type="button" @click="detail = ''">关闭</button>
        </div>
      </div>
    </div>
  </div>
</template>