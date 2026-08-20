document.addEventListener('DOMContentLoaded', () => {
    const dropZone = document.getElementById('drop-zone');
    const fileInput = document.getElementById('file-input');
    const fileList = document.getElementById('file-list');
    const btnProcess = document.getElementById('btn-process');
    const autoDetectToggle = document.getElementById('auto-detect');
    const manualDateGroup = document.getElementById('manual-date-group');
    const resultSection = document.getElementById('result-section');
    const btnReset = document.getElementById('btn-reset');
    const loader = document.getElementById('loader');

    let selectedFiles = [];

    // Toggle manual dates
    autoDetectToggle.addEventListener('change', (e) => {
        if (e.target.checked) {
            manualDateGroup.classList.add('hidden');
        } else {
            manualDateGroup.classList.remove('hidden');
        }
    });

    // File input click
    dropZone.addEventListener('click', () => {
        fileInput.click();
    });

    // File input change
    fileInput.addEventListener('change', (e) => {
        handleFiles(e.target.files);
    });

    // Drag & Drop
    dropZone.addEventListener('dragover', (e) => {
        e.preventDefault();
        dropZone.classList.add('dragover');
    });

    dropZone.addEventListener('dragleave', () => {
        dropZone.classList.remove('dragover');
    });

    dropZone.addEventListener('drop', (e) => {
        e.preventDefault();
        dropZone.classList.remove('dragover');
        handleFiles(e.dataTransfer.files);
    });

    function handleFiles(files) {
        for (let i = 0; i < files.length; i++) {
            const file = files[i];
            const fileNameLower = file.name.toLowerCase();
            if (fileNameLower.endsWith('.csv') || fileNameLower.endsWith('.json')) {
                // Check if not already added
                if (!selectedFiles.some(f => f.name === file.name)) {
                    selectedFiles.push(file);
                }
            } else {
                alert(`El archivo ${file.name} no es un CSV o JSON válido.`);
            }
        }
        updateFileList();
    }

    function updateFileList() {
        fileList.innerHTML = '';
        selectedFiles.forEach((file, index) => {
            const item = document.createElement('div');
            item.className = 'file-item';
            
            const icon = file.name.endsWith('.json') ? 'file-json' : 'file-spreadsheet';
            
            item.innerHTML = `
                <div class="file-item-info">
                    <i data-lucide="${icon}"></i>
                    <span>${file.name}</span>
                </div>
                <button class="remove-file" data-index="${index}">
                    <i data-lucide="x"></i>
                </button>
            `;
            fileList.appendChild(item);
        });
        
        lucide.createIcons();

        // Add event listeners to remove buttons
        document.querySelectorAll('.remove-file').forEach(btn => {
            btn.addEventListener('click', (e) => {
                e.stopPropagation();
                const index = parseInt(e.currentTarget.getAttribute('data-index'));
                selectedFiles.splice(index, 1);
                updateFileList();
            });
        });

        // Enable/Disable process button
        btnProcess.disabled = selectedFiles.length === 0;
    }

    // Process button click
    btnProcess.addEventListener('click', async () => {
        const autodetectar = autoDetectToggle.checked;
        const mes = document.getElementById('mes').value;
        const anio = document.getElementById('anio').value;

        if (!autodetectar && (!mes || !anio)) {
            alert('Por favor, selecciona el mes y el año objetivo.');
            return;
        }

        const formData = new FormData();
        selectedFiles.forEach(file => {
            formData.append('files[]', file);
        });
        formData.append('autodetectar', autodetectar);
        if (!autodetectar) {
            formData.append('mes', mes);
            formData.append('anio', anio);
        }

        loader.classList.remove('hidden');

        // Reset progress bar
        const progressFill = document.getElementById('progress-fill');
        const progressGlow = document.getElementById('progress-glow');
        const progressPercentage = document.getElementById('progress-percentage');
        const progressStatus = document.getElementById('progress-status');
        
        progressFill.style.width = '0%';
        progressGlow.style.width = '0%';
        progressPercentage.textContent = '0%';
        progressStatus.textContent = 'Preparando...';

        // Start polling for progress
        const progressInterval = setInterval(async () => {
            try {
                const res = await fetch('/api/progress');
                const prog = await res.json();
                
                let percent = 0;
                if (prog.total > 0) {
                    percent = Math.round((prog.current / prog.total) * 100);
                }
                
                progressFill.style.width = `${percent}%`;
                progressGlow.style.width = `${percent}%`;
                progressPercentage.textContent = `${percent}%`;
                progressStatus.textContent = prog.message;
            } catch(e) {
                // Ignore polling errors
            }
        }, 200);

        try {
            const response = await fetch('/api/procesar', {
                method: 'POST',
                body: formData
            });

            const data = await response.json();

            clearInterval(progressInterval);
            progressFill.style.width = '100%';
            progressGlow.style.width = '100%';
            progressPercentage.textContent = '100%';
            
            setTimeout(() => {
                loader.classList.add('hidden');
                
                const resultIcon = document.getElementById('result-icon');
                const resultTitle = document.getElementById('result-title');
                const resultMessage = document.getElementById('result-message');

                if (response.ok) {
                    resultIcon.setAttribute('data-lucide', 'check-circle');
                    resultIcon.className = 'icon-success';
                    resultTitle.textContent = 'Proceso Completado';
                    resultMessage.innerHTML = `${data.message}<br><br><b>Archivos guardados en:</b><br>${data.rutas.corregidos}<br>${data.rutas.logs}`;
                } else {
                    resultIcon.setAttribute('data-lucide', 'alert-circle');
                    resultIcon.className = 'icon-error';
                    resultTitle.textContent = 'Error en el Proceso';
                    resultMessage.textContent = data.error || 'Ocurrió un error desconocido.';
                }

                lucide.createIcons();
                
                // Show result, hide main form
                document.querySelector('.glass-card').classList.add('hidden');
                resultSection.classList.remove('hidden');
            }, 500); // Give it a tiny delay to show 100%

        } catch (error) {
            clearInterval(progressInterval);
            loader.classList.add('hidden');
            alert('Error de conexión con el servidor.');
        }
    });

    // Reset button
    btnReset.addEventListener('click', () => {
        selectedFiles = [];
        updateFileList();
        
        // Reset UI
        document.querySelector('.glass-card').classList.remove('hidden');
        resultSection.classList.add('hidden');
        fileInput.value = '';
    });
});
