document.addEventListener('DOMContentLoaded', () => {
    document.querySelectorAll('.upload-zone').forEach((zone) => {
        const input = zone.querySelector('input[type="file"]');
        const form = zone.closest('form');
        if (!input || !form) return;

        const submitButton = form.querySelector('button[type="submit"]');
        const loading = form.querySelector('.loading-spinner');
        const heading = zone.querySelector('h4');
        const fileList = form.querySelector('.upload-file-list');

        const formatBytes = (bytes) => {
            if (!bytes) return '0 B';
            const units = ['B', 'KB', 'MB', 'GB'];
            const index = Math.min(Math.floor(Math.log(bytes) / Math.log(1024)), units.length - 1);
            return `${(bytes / Math.pow(1024, index)).toFixed(index === 0 ? 0 : 1)} ${units[index]}`;
        };

        const validateAndShowFiles = (files) => {
            const pdfFiles = Array.from(files).filter((file) =>
                file.type === 'application/pdf' || file.name.toLowerCase().endsWith('.pdf')
            );

            if (!pdfFiles.length) {
                input.value = '';
                if (submitButton) submitButton.disabled = true;
                if (heading) heading.textContent = 'Select at least one PDF file';
                zone.classList.add('upload-error');
                setTimeout(() => zone.classList.remove('upload-error'), 500);
                return;
            }

            if (heading) {
                heading.textContent = pdfFiles.length === 1
                    ? '1 PDF ready to process'
                    : `${pdfFiles.length} PDFs ready to process`;
            }

            if (fileList) {
                fileList.innerHTML = pdfFiles.map((file) => `
                    <div class="upload-file-item">
                        <span><i class="fas fa-file-pdf me-2 text-danger"></i>${file.name}</span>
                        <span class="text-muted">${formatBytes(file.size)}</span>
                    </div>
                `).join('');
                fileList.classList.add('visible');
            }

            if (submitButton) submitButton.disabled = false;
        };

        ['dragenter', 'dragover'].forEach((eventName) => {
            zone.addEventListener(eventName, (event) => {
                event.preventDefault();
                zone.classList.add('is-dragging');
            });
        });

        ['dragleave', 'drop'].forEach((eventName) => {
            zone.addEventListener(eventName, (event) => {
                event.preventDefault();
                zone.classList.remove('is-dragging');
            });
        });

        zone.addEventListener('drop', (event) => {
            if (!event.dataTransfer?.files?.length) return;
            validateAndShowFiles(event.dataTransfer.files);
            try {
                input.files = event.dataTransfer.files;
            } catch (_) {
                // Browsers that block assigning FileList still retain the selected files in the drop event.
            }
        });

        input.addEventListener('change', () => validateAndShowFiles(input.files));

        form.addEventListener('submit', () => {
            if (submitButton) submitButton.style.display = 'none';
            if (loading) loading.style.display = 'block';
        });
    });

    document.querySelectorAll('.modern-table').forEach((tableWrapper) => {
        const table = tableWrapper.querySelector('table');
        if (!table) return;

        const toolbar = tableWrapper.previousElementSibling;
        const searchInput = toolbar?.querySelector('[data-table-search]');
        const countLabel = toolbar?.querySelector('[data-table-count]');
        const tbody = table.querySelector('tbody');
        const headers = Array.from(table.querySelectorAll('thead th'));
        const pagination = tableWrapper.nextElementSibling;
        const pageLabel = pagination?.querySelector('[data-page-label]');
        const previousButton = pagination?.querySelector('[data-page-prev]');
        const nextButton = pagination?.querySelector('[data-page-next]');
        const pageSize = 25;
        let sortColumn = -1;
        let sortDirection = 1;
        let page = 1;

        const getRows = () => Array.from(tbody?.querySelectorAll('tr') || []);

        const render = () => {
            let rows = getRows();
            const filter = searchInput?.value.trim().toLowerCase() || '';

            rows.forEach((row) => {
                row.style.display = row.textContent.toLowerCase().includes(filter) ? '' : 'none';
            });

            let visibleRows = rows.filter((row) => row.style.display !== 'none');

            if (sortColumn >= 0) {
                visibleRows.sort((left, right) => {
                    const a = left.children[sortColumn]?.textContent.trim() || '';
                    const b = right.children[sortColumn]?.textContent.trim() || '';
                    const numericA = Number(a.replace(/[^0-9.-]/g, ''));
                    const numericB = Number(b.replace(/[^0-9.-]/g, ''));
                    const comparison = (!Number.isNaN(numericA) && !Number.isNaN(numericB) && a !== '' && b !== '')
                        ? numericA - numericB
                        : a.localeCompare(b, undefined, { numeric: true });
                    return comparison * sortDirection;
                });
                visibleRows.forEach((row) => tbody.appendChild(row));
            }

            const pageCount = Math.max(1, Math.ceil(visibleRows.length / pageSize));
            page = Math.min(page, pageCount);
            visibleRows.forEach((row, index) => {
                row.style.display = (index >= (page - 1) * pageSize && index < page * pageSize) ? '' : 'none';
            });

            if (countLabel) {
                countLabel.textContent = visibleRows.length === 1
                    ? '1 result'
                    : `${visibleRows.length} results`;
            }
            if (pageLabel) pageLabel.textContent = `Page ${page} of ${pageCount}`;
            if (previousButton) previousButton.disabled = page <= 1;
            if (nextButton) nextButton.disabled = page >= pageCount;
        };

        searchInput?.addEventListener('input', () => {
            page = 1;
            render();
        });

        headers.forEach((header, index) => {
            header.addEventListener('click', () => {
                if (sortColumn === index) {
                    sortDirection *= -1;
                } else {
                    sortColumn = index;
                    sortDirection = 1;
                }
                headers.forEach((item) => item.classList.remove('sort-asc', 'sort-desc'));
                header.classList.add(sortDirection === 1 ? 'sort-asc' : 'sort-desc');
                page = 1;
                render();
            });
        });

        previousButton?.addEventListener('click', () => {
            page--;
            render();
        });

        nextButton?.addEventListener('click', () => {
            page++;
            render();
        });

        render();
    });

    document.querySelectorAll('[href*="/download/"]').forEach((button) => {
        button.addEventListener('click', () => {
            const original = button.innerHTML;
            button.innerHTML = '<i class="fas fa-check me-2"></i>Downloaded';
            setTimeout(() => { button.innerHTML = original; }, 2000);
        });
    });
});
