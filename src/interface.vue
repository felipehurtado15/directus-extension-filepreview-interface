<template>
  <div class="file-preview-advanced">
    <!-- Loading State -->
    <div v-if="loading" class="loading-container">
      <div class="spinner"></div>
      <p>Cargando archivos...</p>
    </div>

    <!-- No Files State -->
    <div v-else-if="!files || files.length === 0" class="no-files">
      <svg xmlns="http://www.w3.org/2000/svg" width="48" height="48" viewBox="0 0 24 24" fill="none"
        stroke="currentColor" stroke-width="2">
        <path d="M13 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V9z"></path>
        <polyline points="13 2 13 9 20 9"></polyline>
      </svg>
      <p>No hay archivos para previsualizar</p>
    </div>

    <!-- Files Preview -->
    <div v-else class="preview-container">
      <!-- Main Viewer -->
      <div class="main-viewer" :style="{ maxHeight: maxHeight + 'px' }">
        <!-- Navigation Arrows for Multiple Files -->
        <button v-if="files.length > 1" class="nav-button prev" @click="prevFile" :disabled="currentIndex === 0">
          <svg xmlns="http://www.w3.org/2000/svg" width="24" height="24" viewBox="0 0 24 24" fill="none"
            stroke="currentColor" stroke-width="2">
            <polyline points="15 18 9 12 15 6"></polyline>
          </svg>
        </button>

        <!-- File Content -->
        <div class="file-content">
          <!-- Video -->
          <video v-if="currentFileType.category === 'video'" :src="currentSrc" controls :autoplay="autoPlay"
            class="media-element">
            Tu navegador no soporta la reproducción de video.
          </video>

          <!-- Audio -->
          <div v-else-if="currentFileType.category === 'audio'" style="width: 100%; height:220px;">
            <audio style="height: 100px;" :src="currentSrc" controls :autoplay="autoPlay" class="audio-element">
              Tu navegador no soporta la reproducción de audio.
            </audio>
          </div>

          <!-- Image -->
          <img v-else-if="currentFileType.category === 'image'" :src="currentSrc"
            :alt="currentFile.title || currentFile.filename_download" class="media-element" />

          <!-- PDF -->
          <iframe v-else-if="currentFileType.category === 'pdf'" :src="currentSrc" frameborder="0"
            class="document-frame"></iframe>

          <!-- Office Documents (Word, Excel, PowerPoint) - Preview con info y descarga -->
          <div v-else-if="['doc', 'xls', 'ppt'].includes(currentFileType.category)" class="office-preview">
            <div class="office-icon">
              <!-- Word Icon -->
              <svg v-if="currentFileType.category === 'doc'" xmlns="http://www.w3.org/2000/svg" width="80" height="80"
                viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.5">
                <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"></path>
                <polyline points="14 2 14 8 20 8"></polyline>
                <line x1="16" y1="13" x2="8" y2="13"></line>
                <line x1="16" y1="17" x2="8" y2="17"></line>
                <polyline points="10 9 9 9 8 9"></polyline>
              </svg>
              <!-- Excel Icon -->
              <svg v-else-if="currentFileType.category === 'xls'" xmlns="http://www.w3.org/2000/svg" width="80"
                height="80" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.5">
                <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"></path>
                <polyline points="14 2 14 8 20 8"></polyline>
                <line x1="8" y1="13" x2="16" y2="13"></line>
                <line x1="8" y1="17" x2="16" y2="17"></line>
                <line x1="12" y1="9" x2="12" y2="21"></line>
              </svg>
              <!-- PowerPoint Icon -->
              <svg v-else xmlns="http://www.w3.org/2000/svg" width="80" height="80" viewBox="0 0 24 24" fill="none"
                stroke="currentColor" stroke-width="1.5">
                <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"></path>
                <polyline points="14 2 14 8 20 8"></polyline>
                <rect x="8" y="12" width="8" height="6"></rect>
              </svg>
            </div>

            <h3>{{ currentFile.title || currentFile.filename_download }}</h3>
            <p class="file-meta">
              <span class="file-type-badge">{{ getFileTypeName(currentFileType.category) }}</span>
              <span>{{ formatFileSize(currentFile.filesize) }}</span>
            </p>

            <div class="office-actions">
              <a :href="downloadUrl" download class="btn-primary">
                <svg xmlns="http://www.w3.org/2000/svg" width="20" height="20" viewBox="0 0 24 24" fill="none"
                  stroke="currentColor" stroke-width="2">
                  <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"></path>
                  <polyline points="7 10 12 15 17 10"></polyline>
                  <line x1="12" y1="15" x2="12" y2="3"></line>
                </svg>
                Descargar documento
              </a>

              <a :href="getOfficeOnlineUrl()" target="_blank" rel="noopener noreferrer" class="btn-secondary">
                <svg xmlns="http://www.w3.org/2000/svg" width="20" height="20" viewBox="0 0 24 24" fill="none"
                  stroke="currentColor" stroke-width="2">
                  <path d="M18 13v6a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V8a2 2 0 0 1 2-2h6"></path>
                  <polyline points="15 3 21 3 21 9"></polyline>
                  <line x1="10" y1="14" x2="21" y2="3"></line>
                </svg>
                Abrir en Office Online
              </a>
            </div>

            <div class="office-info">
              <svg xmlns="http://www.w3.org/2000/svg" width="16" height="16" viewBox="0 0 24 24" fill="none"
                stroke="currentColor" stroke-width="2">
                <circle cx="12" cy="12" r="10"></circle>
                <line x1="12" y1="16" x2="12" y2="12"></line>
                <line x1="12" y1="8" x2="12.01" y2="8"></line>
              </svg>
              <p>Los documentos de Office no pueden previsualizarse directamente por restricciones de seguridad.
                Descarga el archivo o ábrelo en Office Online.</p>
            </div>
          </div>

          <!-- Text Files -->
          <div v-else-if="currentFileType.category === 'text'" class="text-viewer">
            <div class="text-viewer-header">
              <span class="text-viewer-title">{{ currentFile.filename_download }}</span>
              <button @click="copyTextContent" class="copy-button" title="Copiar contenido">
                <svg v-if="!textCopied" xmlns="http://www.w3.org/2000/svg" width="16" height="16" viewBox="0 0 24 24"
                  fill="none" stroke="currentColor" stroke-width="2">
                  <rect x="9" y="9" width="13" height="13" rx="2" ry="2"></rect>
                  <path d="M5 15H4a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h9a2 2 0 0 1 2 2v1"></path>
                </svg>
                <svg v-else xmlns="http://www.w3.org/2000/svg" width="16" height="16" viewBox="0 0 24 24" fill="none"
                  stroke="currentColor" stroke-width="2">
                  <polyline points="20 6 9 17 4 12"></polyline>
                </svg>
                {{ textCopied ? 'Copiado' : 'Copiar' }}
              </button>
            </div>
            <pre>{{ textContent }}</pre>
          </div>

          <!-- Unsupported File Type -->
          <div v-else class="unsupported">
            <svg xmlns="http://www.w3.org/2000/svg" width="64" height="64" viewBox="0 0 24 24" fill="none"
              stroke="currentColor" stroke-width="2">
              <path d="M13 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V9z"></path>
              <polyline points="13 2 13 9 20 9"></polyline>
            </svg>
            <h3>Vista previa no disponible</h3>
            <p>{{ currentFile.filename_download }}</p>
            <p class="file-info">{{ currentFileType.extension.toUpperCase() }} • {{ formatFileSize(currentFile.filesize)
            }}</p>
            <a :href="downloadUrl" download class="download-button">
              <svg xmlns="http://www.w3.org/2000/svg" width="20" height="20" viewBox="0 0 24 24" fill="none"
                stroke="currentColor" stroke-width="2">
                <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"></path>
                <polyline points="7 10 12 15 17 10"></polyline>
                <line x1="12" y1="15" x2="12" y2="3"></line>
              </svg>
              Descargar archivo
            </a>
          </div>

          <!-- File Info Overlay -->
          <div v-if="!['doc', 'xls', 'ppt', 'text'].includes(currentFileType.category)" class="file-info-overlay">
            <span class="file-name">{{ currentFile.filename_download }}</span>
            <span v-if="files.length > 1" class="file-counter">{{ currentIndex + 1 }} / {{ files.length }}</span>
          </div>
        </div>

        <!-- Navigation Arrows -->
        <button v-if="files.length > 1" class="nav-button next" @click="nextFile"
          :disabled="currentIndex === files.length - 1">
          <svg xmlns="http://www.w3.org/2000/svg" width="24" height="24" viewBox="0 0 24 24" fill="none"
            stroke="currentColor" stroke-width="2">
            <polyline points="9 18 15 12 9 6"></polyline>
          </svg>
        </button>

        <!-- Fullscreen Button -->
        <button v-if="!['doc', 'xls', 'ppt'].includes(currentFileType.category)" class="fullscreen-button"
          @click="openFullscreen" title="Ver en pantalla completa">
          <svg xmlns="http://www.w3.org/2000/svg" width="20" height="20" viewBox="0 0 24 24" fill="none"
            stroke="currentColor" stroke-width="2">
            <path d="M8 3H5a2 2 0 0 0-2 2v3m18 0V5a2 2 0 0 0-2-2h-3m0 18h3a2 2 0 0 0 2-2v-3M3 16v3a2 2 0 0 0 2 2h3">
            </path>
          </svg>
        </button>
      </div>

    </div>

    <!-- Fullscreen Modal -->
    <teleport to="body">
      <transition name="modal">
        <div v-if="isFullscreen" class="fullscreen-modal" @click.self="closeFullscreen">
          <div class="fullscreen-content">
            <!-- Close Button -->
            <button class="close-button" @click="closeFullscreen">
              <svg xmlns="http://www.w3.org/2000/svg" width="24" height="24" viewBox="0 0 24 24" fill="none"
                stroke="currentColor" stroke-width="2">
                <line x1="18" y1="6" x2="6" y2="18"></line>
                <line x1="6" y1="6" x2="18" y2="18"></line>
              </svg>
            </button>

            <!-- Navigation in Fullscreen -->
            <button v-if="files.length > 1" class="nav-button-fullscreen prev" @click="prevFile"
              :disabled="currentIndex === 0">
              <svg xmlns="http://www.w3.org/2000/svg" width="32" height="32" viewBox="0 0 24 24" fill="none"
                stroke="currentColor" stroke-width="2">
                <polyline points="15 18 9 12 15 6"></polyline>
              </svg>
            </button>

            <!-- Fullscreen File Content -->
            <div class="fullscreen-viewer">
              <video v-if="currentFileType.category === 'video'" :src="currentSrc" controls autoplay
                class="fullscreen-media"></video>

              <audio v-else-if="currentFileType.category === 'audio'" :src="currentSrc" controls autoplay
                class="fullscreen-audio"></audio>

              <img v-else-if="currentFileType.category === 'image'" :src="currentSrc"
                :alt="currentFile.filename_download" class="fullscreen-media" />

              <iframe v-else-if="currentFileType.category === 'pdf'" :src="currentSrc" frameborder="0"
                class="fullscreen-frame"></iframe>

              <div v-else-if="currentFileType.category === 'text'" class="fullscreen-text">
                <pre>{{ textContent }}</pre>
              </div>

              <div v-else class="fullscreen-unsupported">
                <svg xmlns="http://www.w3.org/2000/svg" width="80" height="80" viewBox="0 0 24 24" fill="none"
                  stroke="currentColor" stroke-width="2">
                  <path d="M13 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V9z"></path>
                  <polyline points="13 2 13 9 20 9"></polyline>
                </svg>
                <h2>Vista previa no disponible</h2>
                <p>{{ currentFile.filename_download }}</p>
                <a :href="downloadUrl" download class="download-button-fullscreen">
                  Descargar archivo
                </a>
              </div>
            </div>

            <button v-if="files.length > 1" class="nav-button-fullscreen next" @click="nextFile"
              :disabled="currentIndex === files.length - 1">
              <svg xmlns="http://www.w3.org/2000/svg" width="32" height="32" viewBox="0 0 24 24" fill="none"
                stroke="currentColor" stroke-width="2">
                <polyline points="9 18 15 12 9 6"></polyline>
              </svg>
            </button>

            <!-- Info Bar -->
            <div class="fullscreen-info">
              <span class="fullscreen-filename">{{ currentFile.filename_download }}</span>
              <span v-if="files.length > 1" class="fullscreen-counter">{{ currentIndex + 1 }} / {{ files.length
              }}</span>
            </div>
          </div>
        </div>
      </transition>
    </teleport>
  </div>
</template>

<script>
import { defineComponent, ref, watch, computed, inject, onMounted, onUnmounted } from 'vue';
import { useApi } from '@directus/extensions-sdk';
import { useRoute } from 'vue-router';

// Utilidades
function getRootPath() {
  const path = window.location.pathname;
  const parts = path.split('/');
  const adminIndex = parts.indexOf('admin');
  const rootPath = parts.slice(0, adminIndex).join('/') + '/';
  return rootPath;
}

function addQueryToPath(path, query) {
  const queryParams = new URLSearchParams(path.split('?')[1] || '');
  for (const [key, value] of Object.entries(query)) {
    queryParams.set(key, value);
  }
  return path.split('?')[0] + '?' + queryParams;
}

function addTokenToURL(url, token) {
  if (!token) return url;
  return addQueryToPath(url, { access_token: token });
}

export default defineComponent({
  props: {
    value: {
      type: [String, Object, Array],
      default: null,
    },
    fileField: {
      type: String,
      default: ''
    },
    fileTable: {
      type: String,
      default: ''
    },
    assetsToken: {
      type: String,
      default: ''
    },
    showThumbnails: {
      type: Boolean,
      default: true
    },
    autoPlay: {
      type: Boolean,
      default: false
    },
    maxHeight: {
      type: Number,
      default: 600
    }
  },
  emits: ['input'],
  setup(props) {
    const api = useApi();
    const values = inject('values');
    const route = useRoute();
    const collection = computed(() => route.params.collection || route.params.collectionId || route.params.collectionName || route.params.collection_slug || null);

    const files = ref([]);
    const loading = ref(false);
    const currentIndex = ref(0);
    const isFullscreen = ref(false);
    const textContent = ref('');
    const textCopied = ref(false);

    // Tipos de archivo soportados
    const fileTypes = {
      // Imágenes
      jpg: { category: 'image', viewable: true },
      jpeg: { category: 'image', viewable: true },
      png: { category: 'image', viewable: true },
      gif: { category: 'image', viewable: true },
      webp: { category: 'image', viewable: true },
      svg: { category: 'image', viewable: true },
      bmp: { category: 'image', viewable: true },
      ico: { category: 'image', viewable: true },

      // Videos
      mp4: { category: 'video', viewable: true },
      webm: { category: 'video', viewable: true },
      ogg: { category: 'video', viewable: true },
      mov: { category: 'video', viewable: true },
      avi: { category: 'video', viewable: true },
      mkv: { category: 'video', viewable: true },

      // Audio
      mp3: { category: 'audio', viewable: true },
      wav: { category: 'audio', viewable: true },
      m4a: { category: 'audio', viewable: true },
      flac: { category: 'audio', viewable: true },
      aac: { category: 'audio', viewable: true },

      // Documentos PDF
      pdf: { category: 'pdf', viewable: true },

      // Documentos Office (solo info y descarga)
      doc: { category: 'doc', viewable: true },
      docx: { category: 'doc', viewable: true },
      xls: { category: 'xls', viewable: true },
      xlsx: { category: 'xls', viewable: true },
      ppt: { category: 'ppt', viewable: true },
      pptx: { category: 'ppt', viewable: true },

      // Archivos de texto
      txt: { category: 'text', viewable: true },
      md: { category: 'text', viewable: true },
      json: { category: 'text', viewable: true },
      xml: { category: 'text', viewable: true },
      csv: { category: 'text', viewable: true },
      js: { category: 'text', viewable: true },
      css: { category: 'text', viewable: true },
      html: { category: 'text', viewable: true },

      // Otros formatos
      rtf: { category: 'doc', viewable: true },
      odt: { category: 'doc', viewable: true },
      ods: { category: 'xls', viewable: true },
      odp: { category: 'ppt', viewable: true },
    };

    // Computed
    const currentFile = computed(() => files.value[currentIndex.value] || null);

    const currentFileType = computed(() => getFileType(currentFile.value));

    const currentSrc = computed(() => {
      if (!currentFile.value) return null;
      const rootPath = getRootPath();
      const baseUrl = currentFileType.value.category === 'video' || currentFileType.value.category === 'audio'
        ? ''
        : window.location.origin;
      const url = `${baseUrl}${rootPath}assets/${currentFile.value.id}`;
      return addTokenToURL(url, props.assetsToken);
    });

    const downloadUrl = computed(() => {
      if (!currentFile.value) return null;
      const rootPath = getRootPath();
      const url = `${window.location.origin}${rootPath}assets/${currentFile.value.id}?download`;
      return addTokenToURL(url, props.assetsToken);
    });

    // Methods
    function getFileType(file) {
      if (!file) return { category: 'unknown', extension: '', viewable: false };

      const filename = file.filename_download || '';
      const extension = filename.split('.').pop().toLowerCase();

      return {
        extension,
        ...(fileTypes[extension] || { category: 'unknown', viewable: false })
      };
    }

    function getFileTypeName(category) {
      const names = {
        doc: 'Documento Word',
        xls: 'Hoja de cálculo Excel',
        ppt: 'Presentación PowerPoint',
        pdf: 'Documento PDF',
        text: 'Archivo de texto',
        image: 'Imagen',
        video: 'Video',
        audio: 'Audio'
      };
      return names[category] || 'Documento';
    }

    function getOfficeOnlineUrl() {
      if (!currentFile.value) return '#';
      return `https://view.officeapps.live.com/op/view.aspx?src=${encodeURIComponent(currentSrc.value)}`;
    }

    function getThumbnailUrl(file) {
      const rootPath = getRootPath();
      const url = `${window.location.origin}${rootPath}assets/${file.id}?width=150&height=150&fit=cover&quality=80`;
      return addTokenToURL(url, props.assetsToken);
    }

    function formatFileSize(bytes) {
      if (!bytes) return '0 B';
      const k = 1024;
      const sizes = ['B', 'KB', 'MB', 'GB'];
      const i = Math.floor(Math.log(bytes) / Math.log(k));
      return Math.round(bytes / Math.pow(k, i) * 100) / 100 + ' ' + sizes[i];
    }

    function nextFile() {
      if (currentIndex.value < files.value.length - 1) {
        currentIndex.value++;
        loadTextContent();
      }
    }

    function prevFile() {
      if (currentIndex.value > 0) {
        currentIndex.value--;
        loadTextContent();
      }
    }

    function openFullscreen() {
      isFullscreen.value = true;
      document.body.style.overflow = 'hidden';
    }

    function closeFullscreen() {
      isFullscreen.value = false;
      document.body.style.overflow = '';
    }

    async function copyTextContent() {
      try {
        await navigator.clipboard.writeText(textContent.value);
        textCopied.value = true;
        setTimeout(() => {
          textCopied.value = false;
        }, 2000);
      } catch (err) {
        console.error('Error copying text:', err);
      }
    }

    async function loadTextContent() {
      if (currentFileType.value.category === 'text' && currentFile.value) {
        try {
          const response = await fetch(currentSrc.value);
          textContent.value = await response.text();
        } catch (err) {
          console.error('Error loading text content:', err);
          textContent.value = 'Error al cargar el contenido del archivo.';
        }
      }
    }

    async function fetchFiles() {
      loading.value = true;
      files.value = [];
      currentIndex.value = 0;

      try {
        const fieldValue = props.fileField && values.value[props.fileField];
        if (!fieldValue) return;

        // Determinar si es un solo archivo o múltiples
        let fileIds = [];

        if (Array.isArray(fieldValue)) {
          fileIds = fieldValue.filter(id => id);
        } else if (typeof fieldValue === 'object' && fieldValue.id) {
          // Objeto de archivo único
          fileIds = [fieldValue.id];
        } else if (typeof fieldValue === 'string') {
          // ID de archivo único
          fileIds = [fieldValue];
        }

        if (fileIds.length === 0) return;

        // Bus
        console.log('prop.fileField', props.fileField);
        console.log('props.value', props.value);



        // Obtener información de todos los archivos
        const filePromises = fileIds.map(async (id) => {
          try {
            console.log('Fetching file ID for', id);
            const idDocumento = await fetchIdDocument(props.fileTable, id);

            const response = await api.get(`/files/${idDocumento}`, {
              params: {
                fields: ['id', 'title', 'width', 'height', 'filesize', 'type', 'filename_download'],
              },
            });

            return response;
          } catch (err) {
            console.error(`Error fetching file ${id}:`, err);
            return null;
          }
        });

        const responses = await Promise.all(filePromises);
        files.value = responses
          .filter(response => response && response.data && response.data.data)
          .map(response => response.data.data)
          .filter(file => getFileType(file).viewable); // Solo archivos visualizables

        // Cargar contenido de texto si es necesario
        if (files.value.length > 0) {
          await loadTextContent();
        }
      } catch (err) {
        console.error('Error fetching files:', err);
      } finally {
        loading.value = false;
      }
    }

    // Devuelve metadata del campo o null en caso de error
    async function fetchIdDocument(collection, valor) {
      try {
        const response = await api.get(`/items/${collection}?filter[id][_eq]=${valor}`);
        return response.data.data[0].directus_files_id || null;
      } catch (err) {
        console.error(`Error fetching field metadata for ${fieldName} in collection ${collection}:`, err);
        return null;
      }
    }

    // Keyboard navigation
    function handleKeydown(event) {
      if (files.value.length <= 1 && event.key !== 'Escape') return;

      if (event.key === 'ArrowLeft') {
        prevFile();
      } else if (event.key === 'ArrowRight') {
        nextFile();
      } else if (event.key === 'Escape' && isFullscreen.value) {
        closeFullscreen();
      }
    }

    // Watchers
    watch(() => values.value, fetchFiles, { immediate: true, deep: true });
    watch(currentIndex, loadTextContent);

    // Lifecycle
    onMounted(() => {
      window.addEventListener('keydown', handleKeydown);
    });

    onUnmounted(() => {
      window.removeEventListener('keydown', handleKeydown);
      document.body.style.overflow = '';
    });

    return {
      files,
      loading,
      currentIndex,
      currentFile,
      currentFileType,
      currentSrc,
      downloadUrl,
      isFullscreen,
      textContent,
      textCopied,
      getFileType,
      getFileTypeName,
      getOfficeOnlineUrl,
      getThumbnailUrl,
      formatFileSize,
      nextFile,
      prevFile,
      openFullscreen,
      closeFullscreen,
      copyTextContent,
    };
  }
});
</script>

<style scoped>
.file-preview-advanced {
  width: 100%;
  position: relative;
}

/* Loading State */
.loading-container {
  display: flex;
  flex-direction: column;
  align-items: center;
  justify-content: center;
  padding: 60px 20px;
  color: var(--foreground-subdued);
}

.spinner {
  width: 40px;
  height: 40px;
  border: 3px solid var(--border-normal);
  border-top-color: var(--primary);
  border-radius: 50%;
  animation: spin 0.8s linear infinite;
  margin-bottom: 16px;
}

@keyframes spin {
  to {
    transform: rotate(360deg);
  }
}

/* No Files State */
.no-files {
  display: flex;
  flex-direction: column;
  align-items: center;
  justify-content: center;
  padding: 60px 20px;
  color: var(--foreground-subdued);
  background: var(--background-subdued);
  border-radius: 8px;
}

.no-files svg {
  margin-bottom: 16px;
  opacity: 0.5;
}

.no-files p {
  margin: 0;
  font-size: 14px;
}

/* Preview Container */
.preview-container {
  width: 100%;
}

.main-viewer {
  position: relative;
  width: 100%;
  background: var(--background-normal);
  border-radius: 8px;
  overflow: hidden;
  box-shadow: 0 2px 8px rgba(0, 0, 0, 0.1);
}

.file-content {
  position: relative;
  width: 100%;
  height: 100%;
  display: flex;
  align-items: center;
  justify-content: center;
  background: #ecf3f4;
}

/* Media Elements */
.media-element {
  max-width: 100%;
  max-height: 100%;
  object-fit: contain;
  display: block;
}

.audio-element {
  width: 100%;
  padding: 20px;
  background: var(--background-normal);
}

.document-frame {
  width: 100%;
  height: 600px;
  border: none;
}

/* Office Document Preview */
.office-preview {
  width: 100%;
  padding: 60px 40px;
  background: var(--background-page);
  text-align: center;
  display: flex;
  flex-direction: column;
  align-items: center;
  gap: 24px;
}

.office-icon {
  color: var(--primary);
  opacity: 0.8;
}

.office-icon svg {
  filter: drop-shadow(0 4px 12px rgba(0, 0, 0, 0.1));
}

.office-preview h3 {
  margin: 0;
  font-size: 20px;
  font-weight: 600;
  color: var(--foreground-normal);
  max-width: 600px;
  word-break: break-word;
}

.file-meta {
  display: flex;
  align-items: center;
  gap: 12px;
  color: var(--foreground-subdued);
  font-size: 14px;
}

.file-type-badge {
  background: var(--primary-10);
  color: var(--primary);
  padding: 4px 12px;
  border-radius: 12px;
  font-weight: 500;
  font-size: 13px;
}

.office-actions {
  display: flex;
  gap: 12px;
  flex-wrap: wrap;
  justify-content: center;
}

.btn-primary,
.btn-secondary {
  display: inline-flex;
  align-items: center;
  gap: 8px;
  padding: 12px 24px;
  border-radius: 6px;
  text-decoration: none;
  font-weight: 500;
  transition: all 0.2s;
  font-size: 14px;
}

.btn-primary {
  background: var(--primary);
  color: white;
}

.btn-primary:hover {
  background: var(--primary-125);
  transform: translateY(-2px);
  box-shadow: 0 4px 12px rgba(0, 0, 0, 0.15);
}

.btn-secondary {
  background: var(--background-normal);
  color: var(--foreground-normal);
  border: 1px solid var(--border-normal);
}

.btn-secondary:hover {
  background: var(--background-subdued);
  transform: translateY(-2px);
  box-shadow: 0 4px 12px rgba(0, 0, 0, 0.1);
}

.office-info {
  display: flex;
  gap: 12px;
  align-items: flex-start;
  background: var(--background-subdued);
  padding: 16px 20px;
  border-radius: 8px;
  max-width: 600px;
  text-align: left;
}

.office-info svg {
  flex-shrink: 0;
  color: var(--primary);
  margin-top: 2px;
}

.office-info p {
  margin: 0;
  font-size: 13px;
  line-height: 1.6;
  color: var(--foreground-subdued);
}

/* Text Viewer */
.text-viewer {
  width: 100%;
  height: 600px;
  overflow: auto;
  background: var(--background-page);
  display: flex;
  flex-direction: column;
}

.text-viewer-header {
  display: flex;
  justify-content: space-between;
  align-items: center;
  padding: 16px 24px;
  background: var(--background-normal);
  border-bottom: 1px solid var(--border-normal);
  position: sticky;
  top: 0;
  z-index: 10;
}

.text-viewer-title {
  font-weight: 500;
  font-size: 14px;
  color: var(--foreground-normal);
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.copy-button {
  display: flex;
  align-items: center;
  gap: 6px;
  padding: 6px 12px;
  background: var(--background-subdued);
  border: 1px solid var(--border-normal);
  border-radius: 4px;
  color: var(--foreground-normal);
  cursor: pointer;
  font-size: 12px;
  font-weight: 500;
  transition: all 0.2s;
}

.copy-button:hover {
  background: var(--background-normal);
  border-color: var(--primary);
  color: var(--primary);
}

.text-viewer pre {
  margin: 0;
  padding: 24px;
  font-family: 'Monaco', 'Menlo', 'Consolas', monospace;
  font-size: 13px;
  line-height: 1.6;
  white-space: pre-wrap;
  word-wrap: break-word;
  color: var(--foreground-normal);
  flex: 1;
}

/* Unsupported Files */
.unsupported {
  display: flex;
  flex-direction: column;
  align-items: center;
  justify-content: center;
  padding: 80px 40px;
  background: var(--background-subdued);
  text-align: center;
}

.unsupported svg {
  margin-bottom: 24px;
  color: var(--foreground-subdued);
}

.unsupported h3 {
  margin: 0 0 8px;
  font-size: 18px;
  font-weight: 600;
  color: var(--foreground-normal);
}

.unsupported p {
  margin: 0 0 4px;
  color: var(--foreground-subdued);
}

.file-info {
  font-size: 12px;
  margin-bottom: 24px !important;
}

.download-button {
  display: inline-flex;
  align-items: center;
  gap: 8px;
  padding: 10px 20px;
  background: var(--primary);
  color: white;
  border-radius: 6px;
  text-decoration: none;
  font-weight: 500;
  transition: all 0.2s;
}

.download-button:hover {
  background: var(--primary-125);
  transform: translateY(-1px);
}

.download-button svg {
  width: 16px;
  height: 16px;
}

/* File Info Overlay */
.file-info-overlay {
  position: absolute;
  bottom: 0;
  left: 0;
  right: 0;
  padding: 16px 20px;
  background: linear-gradient(to top, rgba(0, 0, 0, 0.8), transparent);
  display: flex;
  justify-content: space-between;
  align-items: center;
  color: white;
  font-size: 13px;
  z-index: 10;
}

.file-name {
  font-weight: 500;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
  max-width: 70%;
}

.file-counter {
  font-size: 12px;
  opacity: 0.9;
  background: rgba(255, 255, 255, 0.2);
  padding: 4px 12px;
  border-radius: 12px;
}

/* Navigation Buttons */
.nav-button {
  position: absolute;
  top: 50%;
  transform: translateY(-50%);
  background: rgba(0, 0, 0, 0.6);
  border: none;
  color: white;
  width: 48px;
  height: 48px;
  border-radius: 50%;
  cursor: pointer;
  display: flex;
  align-items: center;
  justify-content: center;
  transition: all 0.2s;
  z-index: 20;
  backdrop-filter: blur(4px);
}

.nav-button:hover:not(:disabled) {
  background: rgba(0, 0, 0, 0.8);
  transform: translateY(-50%) scale(1.1);
}

.nav-button:disabled {
  opacity: 0.3;
  cursor: not-allowed;
}

.nav-button.prev {
  left: 16px;
}

.nav-button.next {
  right: 16px;
}

/* Fullscreen Button */
.fullscreen-button {
  position: absolute;
  top: 16px;
  right: 16px;
  background: rgba(0, 0, 0, 0.6);
  border: none;
  color: white;
  width: 40px;
  height: 40px;
  border-radius: 8px;
  cursor: pointer;
  display: flex;
  align-items: center;
  justify-content: center;
  transition: all 0.2s;
  z-index: 30;
  backdrop-filter: blur(4px);
}

.fullscreen-button:hover {
  background: rgba(0, 0, 0, 0.8);
  transform: scale(1.05);
}

/* Thumbnails */
.thumbnails-container {
  margin-top: 16px;
  overflow: hidden;
}

.thumbnails-scroll {
  display: flex;
  gap: 12px;
  overflow-x: auto;
  padding: 8px 4px;
  scroll-behavior: smooth;
}

.thumbnails-scroll::-webkit-scrollbar {
  height: 6px;
}

.thumbnails-scroll::-webkit-scrollbar-track {
  background: var(--background-subdued);
  border-radius: 3px;
}

.thumbnails-scroll::-webkit-scrollbar-thumb {
  background: var(--border-normal);
  border-radius: 3px;
}

.thumbnails-scroll::-webkit-scrollbar-thumb:hover {
  background: var(--foreground-subdued);
}

.thumbnail {
  flex-shrink: 0;
  width: 100px;
  height: 100px;
  border-radius: 6px;
  overflow: hidden;
  cursor: pointer;
  border: 3px solid transparent;
  transition: all 0.2s;
  background: var(--background-subdued);
  display: flex;
  align-items: center;
  justify-content: center;
}

.thumbnail:hover {
  transform: translateY(-2px);
  box-shadow: 0 4px 12px rgba(0, 0, 0, 0.15);
}

.thumbnail.active {
  border-color: var(--primary);
  box-shadow: 0 0 0 1px var(--primary);
}

.thumbnail img {
  width: 100%;
  height: 100%;
  object-fit: cover;
}

.thumbnail-icon {
  display: flex;
  flex-direction: column;
  align-items: center;
  gap: 8px;
  color: var(--foreground-subdued);
}

.thumbnail-ext {
  font-size: 11px;
  font-weight: 600;
  text-transform: uppercase;
  color: var(--foreground-subdued);
}

/* Fullscreen Modal */
.fullscreen-modal {
  position: fixed;
  top: 0;
  left: 0;
  right: 0;
  bottom: 0;
  background: rgba(0, 0, 0, 0.95);
  z-index: 9999;
  display: flex;
  align-items: center;
  justify-content: center;
  backdrop-filter: blur(8px);
}

.fullscreen-content {
  position: relative;
  width: 100%;
  height: 100%;
  display: flex;
  align-items: center;
  justify-content: center;
}

.close-button {
  position: absolute;
  top: 24px;
  right: 24px;
  background: rgba(255, 255, 255, 0.1);
  border: none;
  color: white;
  width: 48px;
  height: 48px;
  border-radius: 50%;
  cursor: pointer;
  display: flex;
  align-items: center;
  justify-content: center;
  transition: all 0.2s;
  z-index: 100;
  backdrop-filter: blur(10px);
}

.close-button:hover {
  background: rgba(255, 255, 255, 0.2);
  transform: rotate(90deg);
}

.nav-button-fullscreen {
  position: absolute;
  top: 50%;
  transform: translateY(-50%);
  background: rgba(255, 255, 255, 0.1);
  border: none;
  color: white;
  width: 56px;
  height: 56px;
  border-radius: 50%;
  cursor: pointer;
  display: flex;
  align-items: center;
  justify-content: center;
  transition: all 0.2s;
  z-index: 100;
  backdrop-filter: blur(10px);
}

.nav-button-fullscreen:hover:not(:disabled) {
  background: rgba(255, 255, 255, 0.2);
  transform: translateY(-50%) scale(1.1);
}

.nav-button-fullscreen:disabled {
  opacity: 0.2;
  cursor: not-allowed;
}

.nav-button-fullscreen.prev {
  left: 32px;
}

.nav-button-fullscreen.next {
  right: 32px;
}

.fullscreen-viewer {
  width: 100%;
  height: 100%;
  display: flex;
  align-items: center;
  justify-content: center;
  padding: 80px 120px;
}

.fullscreen-media {
  max-width: 100%;
  max-height: 100%;
  object-fit: contain;
}

.fullscreen-audio {
  width: 80%;
  max-width: 800px;
}

.fullscreen-frame {
  width: 100%;
  height: 100%;
  border: none;
  background: white;
}

.fullscreen-text {
  width: 100%;
  height: 100%;
  overflow: auto;
  background: #1e1e1e;
  padding: 40px;
}

.fullscreen-text pre {
  margin: 0;
  font-family: 'Monaco', 'Menlo', 'Consolas', monospace;
  font-size: 14px;
  line-height: 1.6;
  white-space: pre-wrap;
  word-wrap: break-word;
  color: #d4d4d4;
}

.fullscreen-unsupported {
  display: flex;
  flex-direction: column;
  align-items: center;
  justify-content: center;
  color: white;
  text-align: center;
}

.fullscreen-unsupported svg {
  margin-bottom: 24px;
  opacity: 0.7;
}

.fullscreen-unsupported h2 {
  margin: 0 0 12px;
  font-size: 24px;
  font-weight: 600;
}

.fullscreen-unsupported p {
  margin: 0 0 32px;
  font-size: 16px;
  opacity: 0.8;
}

.download-button-fullscreen {
  display: inline-flex;
  align-items: center;
  gap: 10px;
  padding: 14px 28px;
  background: white;
  color: #000;
  border-radius: 8px;
  text-decoration: none;
  font-weight: 600;
  transition: all 0.2s;
}

.download-button-fullscreen:hover {
  transform: translateY(-2px);
  box-shadow: 0 8px 24px rgba(255, 255, 255, 0.3);
}

.fullscreen-info {
  position: absolute;
  bottom: 0;
  left: 0;
  right: 0;
  padding: 24px 32px;
  background: linear-gradient(to top, rgba(0, 0, 0, 0.8), transparent);
  display: flex;
  justify-content: space-between;
  align-items: center;
  color: white;
  z-index: 90;
}

.fullscreen-filename {
  font-weight: 500;
  font-size: 15px;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
  max-width: 70%;
}

.fullscreen-counter {
  font-size: 14px;
  background: rgba(255, 255, 255, 0.2);
  padding: 6px 16px;
  border-radius: 16px;
  backdrop-filter: blur(10px);
}

/* Modal Transitions */
.modal-enter-active,
.modal-leave-active {
  transition: opacity 0.3s ease;
}

.modal-enter-from,
.modal-leave-to {
  opacity: 0;
}

/* Responsive */
@media (max-width: 768px) {
  .office-preview {
    padding: 40px 24px;
  }

  .office-actions {
    flex-direction: column;
    width: 100%;
  }

  .btn-primary,
  .btn-secondary {
    width: 100%;
    justify-content: center;
  }

  .fullscreen-viewer {
    padding: 60px 20px;
  }

  .nav-button-fullscreen {
    width: 44px;
    height: 44px;
  }

  .nav-button-fullscreen.prev {
    left: 16px;
  }

  .nav-button-fullscreen.next {
    right: 16px;
  }

  .close-button {
    top: 16px;
    right: 16px;
    width: 44px;
    height: 44px;
  }

  .fullscreen-info {
    padding: 16px 20px;
  }

  .fullscreen-filename {
    font-size: 13px;
    max-width: 60%;
  }

  .thumbnail {
    width: 80px;
    height: 80px;
  }

  .file-info-overlay {
    padding: 12px 16px;
    font-size: 12px;
  }

  .nav-button {
    width: 40px;
    height: 40px;
  }

  .nav-button.prev {
    left: 8px;
  }

  .nav-button.next {
    right: 8px;
  }
}

/* Dark Mode Support */
@media (prefers-color-scheme: dark) {
  .text-viewer {
    background: #1e1e1e;
  }

  .text-viewer pre {
    color: #d4d4d4;
  }
}

/* Accessibility */
.nav-button:focus,
.fullscreen-button:focus,
.close-button:focus,
.nav-button-fullscreen:focus,
.copy-button:focus {
  outline: 2px solid var(--primary);
  outline-offset: 2px;
}

.thumbnail:focus {
  outline: 2px solid var(--primary);
  outline-offset: 2px;
}

/* Print Styles */
@media print {

  .nav-button,
  .fullscreen-button,
  .thumbnails-container,
  .file-info-overlay,
  .office-actions {
    display: none;
  }
}
</style>