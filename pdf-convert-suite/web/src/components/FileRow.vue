<script setup>
import { computed } from 'vue'

const props = defineProps({
  item: { type: Object, required: true }
})
const emit = defineEmits(['remove', 'reset', 'detail'])

const PDF_TARGETS = [
  { value: 'png', label: 'PNG 图片' },
  { value: 'jpg', label: 'JPG 图片' },
  { value: 'docx', label: 'Word 文档' },
  { value: 'xlsx', label: 'Excel 表格' },
  { value: 'pptx', label: 'PPT 演示' }
]

const EXT_LABEL = {
  pdf: 'PDF',
  doc: 'Word',
  docx: 'Word',
  xls: 'Excel',
  xlsx: 'Excel',
  ppt: 'PPT',
  pptx: 'PPT'
}

const STATUS_TEXT = {
  idle: '待转换',
  queued: '排队中',
  running: '转换中',
  done: '已完成',
  failed: '失败'
}

const isPdf = computed(() => props.item.ext === 'pdf')
const locked = computed(() => ['queued', 'running', 'done'].includes(props.item.status))
const extLabel = computed(() => EXT_LABEL[props.item.ext] || props.item.ext.toUpperCase())
const statusText = computed(() => STATUS_TEXT[props.item.status] || '待转换')
const sizeText = computed(() => {
  const bytes = props.item.size
  if (bytes < 1024) return `${bytes} B`
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`
  return `${(bytes / 1024 / 1024).toFixed(1)} MB`
})
const downloadUrl = computed(() => {
  if (!props.item.jobId || !props.item.output) return ''
  const name = encodeURIComponent(props.item.output.name)
  return `/api/jobs/${props.item.jobId}/download?name=${name}`
})

function onTargetChange() {
  emit('reset', props.item.id)
}
</script>

<template>
  <div class="row" :class="item.status">
    <div class="meta">
      <div class="name" :title="item.name">{{ item.name }}</div>
      <div class="sub">{{ extLabel }} · {{ sizeText }}</div>
    </div>

    <div>
      <select
        v-if="isPdf"
        v-model="item.target"
        :disabled="locked"
        aria-label="目标格式"
        @change="onTargetChange"
      >
        <option v-for="opt in PDF_TARGETS" :key="opt.value" :value="opt.value">{{ opt.label }}</option>
      </select>
      <span v-else class="fixed">转为 PDF</span>
    </div>

    <div>
      <span class="chip" :class="item.status">{{ statusText }}</span>
    </div>

    <div class="actions">
      <a v-if="downloadUrl" class="link" :href="downloadUrl">下载</a>
      <button
        v-else-if="item.message"
        class="error"
        type="button"
        :title="item.message"
        @click="$emit('detail', item.message)"
      >
        {{ item.message }}
      </button>
      <button
        v-if="!locked"
        class="remove"
        type="button"
        aria-label="移除这个文件"
        @click="$emit('remove', item.id)"
      >
        移除
      </button>
    </div>
  </div>
</template>