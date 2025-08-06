window.onload = function() {
            // --- Skrip untuk animasi salju ---
            const canvas = document.getElementById('snow-canvas');
            const ctx = canvas.getContext('2d');
            let snowflakes = [];
            const snowflakeCount = 200;

            function setCanvasSize() {
                canvas.width = window.innerWidth;
                canvas.height = window.innerHeight;
            }

            function createSnowflakes() {
                snowflakes = [];
                for (let i = 0; i < snowflakeCount; i++) {
                    snowflakes.push({
                        x: Math.random() * canvas.width,
                        y: Math.random() * canvas.height,
                        radius: Math.random() * 3 + 1, // Radius 1 hingga 4
                        density: Math.random() * 0.5 + 0.1, // Densitas untuk kecepatan jatuh
                        velocity: Math.random() * 1 + 0.5 // Kecepatan horizontal untuk efek angin
                    });
                }
            }

            function drawSnowflakes() {
                ctx.clearRect(0, 0, canvas.width, canvas.height);
                ctx.fillStyle = 'rgba(255, 255, 255, 0.8)'; // Warna salju putih
                ctx.beginPath();
                for (let i = 0; i < snowflakeCount; i++) {
                    const flake = snowflakes[i];
                    ctx.moveTo(flake.x, flake.y);
                    ctx.arc(flake.x, flake.y, flake.radius, 0, Math.PI * 2, true);
                }
                ctx.fill();
            }

            function moveSnowflakes() {
                for (let i = 0; i < snowflakeCount; i++) {
                    const flake = snowflakes[i];
                    flake.y += flake.density * 2;
                    flake.x += flake.velocity * 0.5;

                    if (flake.y > canvas.height) {
                        flake.y = -flake.radius;
                        flake.x = Math.random() * canvas.width;
                    }

                    if (flake.x > canvas.width || flake.x < 0) {
                        flake.x = Math.random() * canvas.width;
                        flake.y = -flake.radius;
                    }
                }
            }

            function animateSnow() {
                moveSnowflakes();
                drawSnowflakes();
                requestAnimationFrame(animateSnow);
            }

            setCanvasSize();
            createSnowflakes();
            animateSnow();

            window.addEventListener('resize', () => {
                setCanvasSize();
                createSnowflakes();
            });

            // --- Skrip untuk pengecek NIK ganda dari file Excel ---
            const fileInput = document.getElementById('fileInput');
            const keyColumnInput = document.getElementById('keyColumnInput');
            const processButton = document.getElementById('processButton');
            const loadingIndicator = document.getElementById('loadingIndicator');
            const resultsDiv = document.getElementById('results');
            const errorDiv = document.getElementById('error-message');
            const errorText = document.getElementById('error-text');
            const downloadDuplicatesButton = document.getElementById('downloadDuplicatesButton');
            const downloadValidButton = document.getElementById('downloadValidButton');
            const downloadInvalidButton = document.getElementById('downloadInvalidButton');
            const duplicateResolutionSection = document.getElementById('duplicateResolutionSection');
            const duplicateKeysList = document.getElementById('duplicateKeysList');
            const selectedKeyTitle = document.getElementById('selectedKeyTitle');
            const selectedKeySubtitle = document.getElementById('selectedKeySubtitle');
            const duplicateDetailTable = document.getElementById('duplicateDetailTable');
            const downloadFinalDataButton = document.getElementById('downloadFinalDataButton');
            const resolveAllButton = document.getElementById('resolveAllButton');
            
            // Modal elements
            const customModal = document.getElementById('customModal');
            const modalMessage = document.getElementById('modalMessage');
            const modalConfirmBtn = document.getElementById('modalConfirmBtn');
            const modalCancelBtn = document.getElementById('modalCancelBtn');
            const modalOkBtn = document.getElementById('modalOkBtn');
            
            // Elemen ringkasan
            const totalCountElement = document.getElementById('totalCount').querySelector('span');
            const validCountElement = document.getElementById('validCount').querySelector('span');
            const invalidCountElement = document.getElementById('invalidCount').querySelector('span');
            const duplicateCountElement = document.getElementById('duplicateCount').querySelector('span');

            const invalidDataContainer = document.getElementById('invalidDataContainer');

            // Global variables to store the processed data
            let allData = [];
            let invalidData = [];
            let duplicateData = [];
            let validData = [];
            let keyColumnName = '';
            let uniqueDuplicateKeys = [];
            
            // Data sampel hardcode untuk contoh
            const sampleData = [
                // Contoh valid
                { "NIK": "3578011501900001", "Nama": "Andi Santoso", "Alamat": "Jl. Merdeka No. 1", "Email": "andi.s@mail.com" },
                // Contoh duplikat
                { "NIK": "3578011501900001", "Nama": "Andi Santoso Jr.", "Alamat": "Jl. Merdeka No. 1", "Email": "andi.jr@mail.com" },
                // Contoh NIK wanita
                { "NIK": "3578025502910002", "Nama": "Budi Hartono", "Alamat": "Jl. Sudirman No. 2", "Email": "budi.h@mail.com" },
                // Contoh NIK salah format: kurang digit
                { "NIK": "357801150190000", "Nama": "NIK Kurang Angka", "Alamat": "Jl. Salah Ketik 1", "Email": "salah1@example.com" },
                // Contoh NIK salah format: lebih digit
                { "NIK": "35780115019000012", "Nama": "NIK Lebih Angka", "Alamat": "Jl. Salah Ketik 2", "Email": "salah2@example.com" },
                // Contoh NIK salah format: ada huruf
                { "NIK": "357801150190000A", "Nama": "NIK Ada Huruf", "Alamat": "Jl. Salah Ketik 3", "Email": "salah3@example.com" },
                // Contoh NIK salah format: tanggal tidak valid (Februari 30)
                { "NIK": "3578033002920003", "Nama": "Tanggal Salah", "Alamat": "Jl. Tanggal Aneh", "Email": "salah4@example.com" },
            ];
            
            fileInput.addEventListener('change', () => {
                processButton.disabled = fileInput.files.length === 0;
            });

            processButton.addEventListener('click', () => {
                const keyColumn = keyColumnInput.value.trim();

                if (!keyColumn) {
                    showError('Nama kolom kunci tidak boleh kosong.');
                    return;
                }
                
                keyColumnName = keyColumn;

                if (fileInput.files.length > 0) {
                    const file = fileInput.files[0];
                    const reader = new FileReader();
                    reader.onload = function(e) {
                        try {
                            const data = new Uint8Array(e.target.result);
                            const workbook = XLSX.read(data, { type: 'array' });
                            const sheetName = workbook.SheetNames[0];
                            const worksheet = workbook.Sheets[sheetName];
                            const jsonData = XLSX.utils.sheet_to_json(worksheet);

                            if (jsonData.length === 0) {
                                showError('File Excel tidak mengandung data.');
                                return;
                            }
                            if (!jsonData[0].hasOwnProperty(keyColumnName)) {
                                showError(`Kolom '${keyColumnName}' tidak ditemukan di file Excel.`);
                                return;
                            }
                            allData = jsonData;
                            processData(allData);
                        } catch (err) {
                            showError('Gagal membaca file. Pastikan format file benar. ' + err.message);
                        }
                        loadingIndicator.classList.add('hidden');
                        resultsDiv.classList.remove('hidden');
                    };
                    reader.onerror = function(e) {
                        showError('Gagal membaca file. Pastikan format file benar.');
                        loadingIndicator.classList.add('hidden');
                        resultsDiv.classList.remove('hidden');
                    };
                    reader.readAsArrayBuffer(file);
                } else { // Jika tidak ada file, gunakan data contoh
                    allData = sampleData;
                    processData(allData);
                    loadingIndicator.classList.add('hidden');
                    resultsDiv.classList.remove('hidden');
                }
                
                resultsDiv.classList.add('hidden');
                errorDiv.classList.add('hidden');
                loadingIndicator.classList.remove('hidden');
            });

            downloadDuplicatesButton.addEventListener('click', () => {
                downloadExcel(duplicateData, 'data_ganda.xlsx');
            });

            downloadValidButton.addEventListener('click', () => {
                downloadExcel(validData, 'data_valid.xlsx');
            });

            downloadInvalidButton.addEventListener('click', () => {
                downloadExcel(invalidData, 'data_invalid_nik.xlsx');
            });
            
            downloadFinalDataButton.addEventListener('click', () => {
                downloadExcel(validData, 'data_final_valid.xlsx');
            });
            
            resolveAllButton.addEventListener('click', () => {
                showConfirmModal("Apakah Anda yakin ingin menyelesaikan semua data ganda secara otomatis? Ini akan menyimpan data pertama yang ditemukan untuk setiap nilai kunci dan menghapus sisanya.", resolveAllDuplicates);
            });

            function processData(data) {
                invalidData = [];
                duplicateData = [];
                validData = [];

                const validNIKs = [];
                data.forEach(row => {
                    const key = row[keyColumnName];
                    if (keyColumnName.toLowerCase() === 'nik' && !isNIKValid(key)) {
                        invalidData.push(row);
                    } else {
                        validNIKs.push(row);
                    }
                });

                const keyCounts = {};
                validNIKs.forEach(row => {
                    const key = row[keyColumnName];
                    if (key) {
                        keyCounts[key] = (keyCounts[key] || 0) + 1;
                    }
                });

                const duplicates = new Set(Object.keys(keyCounts).filter(key => keyCounts[key] > 1));

                validData = validNIKs.filter(row => !duplicates.has(row[keyColumnName]));
                duplicateData = validNIKs.filter(row => duplicates.has(row[keyColumnName]));
                
                uniqueDuplicateKeys = Array.from(duplicates);

                displayResults();
            }
            
            function isNIKValid(nik) {
                if (!/^\d{16}$/.test(nik)) {
                    return false;
                }

                const dateStr = nik.substring(6, 12);
                let day = parseInt(dateStr.substring(0, 2), 10);
                const month = parseInt(dateStr.substring(2, 4), 10);
                let year = parseInt(dateStr.substring(4, 6), 10);
                
                if (day > 40) {
                    day -= 40;
                }

                const fullYear = (year > 30) ? 1900 + year : 2000 + year;

                const date = new Date(fullYear, month - 1, day);
                
                const isDateValid = date.getFullYear() === fullYear &&
                                    date.getMonth() === month - 1 &&
                                    date.getDate() === day;

                return isDateValid;
            }

            function resolveAllDuplicates() {
                const allDuplicates = [...duplicateData];
                const processedKeys = new Set();
                
                allDuplicates.forEach(row => {
                    const key = row[keyColumnName];
                    if (!processedKeys.has(key)) {
                        validData.push(row);
                        processedKeys.add(key);
                    }
                });

                duplicateData = [];
                uniqueDuplicateKeys = [];
                
                displayResults();
                
                showInfoModal('Semua data ganda telah diselesaikan secara otomatis. Silakan unduh data valid final.');
            }

            function displayResults() {
                totalCountElement.textContent = allData.length;
                validCountElement.textContent = validData.length;
                invalidCountElement.textContent = invalidData.length;
                duplicateCountElement.textContent = duplicateData.length;
                
                if (invalidData.length > 0) {
                    invalidDataContainer.classList.remove('hidden');
                    renderTable(document.getElementById('invalidTable'), invalidData, true);
                } else {
                    invalidDataContainer.classList.add('hidden');
                }

                const duplicateTable = document.getElementById('duplicateTable');
                const noDuplicatesMsg = document.getElementById('noDuplicates');
                if (duplicateData.length > 0) {
                    duplicateDataContainer.classList.remove('hidden');
                    noDuplicatesMsg.classList.add('hidden');
                    renderTable(duplicateTable, duplicateData);
                    downloadDuplicatesButton.classList.remove('hidden');
                    duplicateResolutionSection.classList.remove('hidden');
                    populateDuplicateKeysList(uniqueDuplicateKeys);
                } else {
                    duplicateDataContainer.classList.add('hidden');
                    noDuplicatesMsg.classList.remove('hidden');
                    duplicateTable.innerHTML = '';
                    downloadDuplicatesButton.classList.add('hidden');
                    duplicateResolutionSection.classList.add('hidden');
                }

                const validTable = document.getElementById('validTable');
                if (validData.length > 0) {
                    validDataContainer.classList.remove('hidden');
                    renderTable(validTable, validData);
                    downloadValidButton.classList.remove('hidden');
                    downloadFinalDataButton.classList.remove('hidden');
                } else {
                    validDataContainer.classList.add('hidden');
                    downloadValidButton.classList.add('hidden');
                    downloadFinalDataButton.classList.add('hidden');
                }
            }
            
            function populateDuplicateKeysList(keys) {
                duplicateKeysList.innerHTML = '';
                keys.forEach(key => {
                    const li = document.createElement('li');
                    
                    const keySpan = document.createElement('span');
                    keySpan.textContent = key;
                    keySpan.onclick = () => {
                        displayDuplicateDetail(key);
                        document.querySelectorAll('#duplicateKeysList li span').forEach(item => {
                            item.classList.remove('active');
                        });
                        keySpan.classList.add('active');
                    };
                    
                    const resolveButton = document.createElement('button');
                    resolveButton.textContent = 'Simpan Otomatis';
                    resolveButton.className = 'bg-green-600 text-white text-xs font-semibold py-1 px-2 rounded-md hover:bg-green-700 transition-colors duration-200 ml-2';
                    resolveButton.onclick = () => keepFirstRecord(key);

                    li.appendChild(keySpan);
                    li.appendChild(resolveButton);
                    duplicateKeysList.appendChild(li);
                });
                duplicateDetailTable.innerHTML = '';
                selectedKeyTitle.textContent = 'Detail Data';
                selectedKeySubtitle.textContent = 'Pilih nilai kunci dari daftar di samping untuk melihat detail.';
            }

            function displayDuplicateDetail(key) {
                const detailData = allData.filter(row => row[keyColumnName] === key);
                
                renderTableWithActions(duplicateDetailTable, detailData);
                selectedKeyTitle.textContent = `Detail Data Kunci: ${key}`;
                selectedKeySubtitle.textContent = 'Klik "Simpan" untuk memilih data yang valid.';
            }
            
            function renderTableWithActions(table, data) {
                table.innerHTML = '';
                if (data.length === 0) return;

                const header = table.createTHead();
                const headerRow = header.insertRow();
                const keys = Object.keys(data[0]);
                keys.forEach(key => {
                    const th = document.createElement('th');
                    th.textContent = key;
                    headerRow.appendChild(th);
                });
                const actionTh = document.createElement('th');
                actionTh.textContent = 'Aksi';
                headerRow.appendChild(actionTh);


                const body = table.createTBody();
                data.forEach((row, index) => {
                    const tr = body.insertRow();
                    keys.forEach(key => {
                        const td = document.createElement('td');
                        td.textContent = row[key];
                        td.dataset.key = key;
                        td.dataset.rowIndex = allData.indexOf(row);
                        tr.appendChild(td);
                    });
                    const actionTd = document.createElement('td');
                    const editButton = document.createElement('button');
                    editButton.textContent = 'Edit';
                    editButton.className = 'bg-yellow-500 text-white text-xs py-1 px-2 rounded-md hover:bg-yellow-600 transition-colors duration-200 mr-2';
                    editButton.onclick = () => startEditing(tr, row);
                    
                    const keepButton = document.createElement('button');
                    keepButton.textContent = 'Simpan';
                    keepButton.className = 'bg-green-600 text-white text-xs py-1 px-2 rounded-md hover:bg-green-700 transition-colors duration-200';
                    keepButton.onclick = () => keepRecord(row);
                    
                    actionTd.appendChild(editButton);
                    actionTd.appendChild(keepButton);
                    tr.appendChild(actionTd);
                });
            }
            
            function startEditing(rowElement, rowData) {
                const cells = rowElement.querySelectorAll('td');
                cells.forEach(cell => {
                    const columnName = cell.dataset.key;
                    if (columnName) {
                        cell.contentEditable = true;
                        cell.classList.add('editable');
                        cell.onblur = () => saveEditedCell(cell, rowData, columnName);
                    }
                });
                if (cells.length > 0) cells[0].focus();
            }
            
            function saveEditedCell(cell, rowData, columnName) {
                const newValue = cell.textContent;
                cell.contentEditable = false;
                cell.classList.remove('editable');
                
                rowData[columnName] = newValue;
                
                processData(allData);
                
                displayDuplicateDetail(rowData[keyColumnName]);
            }
            
            function keepRecord(record) {
                const keyToKeep = record[keyColumnName];
                
                if (validData.includes(record)) {
                    return;
                }

                validData.push(record);
                
                duplicateData = duplicateData.filter(row => row[keyColumnName] !== keyToKeep);
                
                uniqueDuplicateKeys = uniqueDuplicateKeys.filter(key => key !== keyToKeep);
                
                displayResults();
                
                duplicateDetailTable.innerHTML = '';
                selectedKeyTitle.textContent = 'Detail Data';
                selectedKeySubtitle.textContent = 'Pilih nilai kunci dari daftar di samping untuk melihat detail.';
                
                showInfoModal(`Data dengan kunci ${keyToKeep} telah disimpan sebagai data valid.`);
            }
            
            function keepFirstRecord(keyToProcess) {
                const firstRecord = duplicateData.find(row => row[keyColumnName] === keyToProcess);
                
                if (firstRecord) {
                    validData.push(firstRecord);

                    duplicateData = duplicateData.filter(row => row[keyColumnName] !== keyToProcess);
                    
                    uniqueDuplicateKeys = uniqueDuplicateKeys.filter(key => key !== keyToProcess);
                    
                    displayResults();
                    
                    duplicateDetailTable.innerHTML = '';
                    selectedKeyTitle.textContent = 'Detail Data';
                    selectedKeySubtitle.textContent = 'Pilih nilai kunci dari daftar di samping untuk melihat detail.';
                } else {
                    showInfoModal(`Nilai kunci ${keyToProcess} tidak ditemukan di data ganda.`);
                }
            }

            function renderTable(table, data, isInvalidTable = false) {
                table.innerHTML = '';
                if (data.length === 0) return;

                const header = table.createTHead();
                const headerRow = header.insertRow();
                const keys = Object.keys(data[0]);
                keys.forEach(key => {
                    const th = document.createElement('th');
                    th.textContent = key;
                    headerRow.appendChild(th);
                });

                const body = table.createTBody();
                data.forEach(row => {
                    const tr = body.insertRow();
                    if (isInvalidTable) {
                        tr.classList.add('invalid-row');
                    }
                    keys.forEach(key => {
                        const td = document.createElement('td');
                        td.textContent = row[key];
                        tr.appendChild(td);
                    });
                });
            }
            
            function downloadExcel(data, filename) {
                if (data.length === 0) {
                    showError('Tidak ada data untuk diunduh.');
                    return;
                }
                
                const worksheet = XLSX.utils.json_to_sheet(data);
                const workbook = XLSX.utils.book_new();
                XLSX.utils.book_append_sheet(workbook, worksheet, "Sheet1");
                XLSX.writeFile(workbook, filename);
            }

            function showError(message) {
                errorText.textContent = message;
                errorDiv.classList.remove('hidden');
                loadingIndicator.classList.add('hidden');
            }

            function closeError() {
                errorDiv.classList.add('hidden');
            }

            // Custom Modal functions
            let modalCallback = null;

            function showConfirmModal(message, callback) {
                modalMessage.textContent = message;
                modalConfirmBtn.classList.remove('hidden');
                modalCancelBtn.classList.remove('hidden');
                modalOkBtn.classList.add('hidden');
                modalCallback = callback;
                customModal.classList.remove('hidden');
            }

            function showInfoModal(message) {
                modalMessage.textContent = message;
                modalConfirmBtn.classList.add('hidden');
                modalCancelBtn.classList.add('hidden');
                modalOkBtn.classList.remove('hidden');
                modalCallback = null;
                customModal.classList.remove('hidden');
            }

            function closeModal() {
                customModal.classList.add('hidden');
            }
            
            modalConfirmBtn.addEventListener('click', () => {
                if (modalCallback) modalCallback();
                closeModal();
            });
            modalCancelBtn.addEventListener('click', () => {
                closeModal();
            });
            modalOkBtn.addEventListener('click', () => {
                closeModal();
            });
        };