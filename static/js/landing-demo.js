import { resultsCsvBlob } from './csv-export.js';

/** Replays the sample already in the page. Its answers are prepared: no AI call, no upload. */
const sample = document.getElementById('sample');
const rows = [...sample.querySelectorAll('tbody tr')];
const status = document.getElementById('sample-status');
const tryButton = document.getElementById('try-sample-btn');
const downloadButton = document.getElementById('download-sample-btn');
const finished = status.textContent;
const wait = ms => new Promise(resolve => setTimeout(resolve, ms));

tryButton.addEventListener('click', async () => {
    const still = matchMedia('(prefers-reduced-motion: reduce)').matches;
    tryButton.disabled = downloadButton.disabled = true;
    sample.scrollIntoView({ behavior: still ? 'auto' : 'smooth', block: 'nearest' });
    rows.forEach(row => row.classList.add('is-pending'));
    status.textContent = `Coding ${rows.length} comments`;
    await wait(still ? 0 : 600);
    for (const row of rows) {
        row.classList.remove('is-pending');
        if (!still) await wait(500);
    }
    status.textContent = finished;
    tryButton.textContent = 'Run the sample again';
    tryButton.disabled = downloadButton.disabled = false;
});

downloadButton.addEventListener('click', () => {
    const columns = ['Comment', 'English', 'Category', 'Confidence', 'Check'];
    const data = rows.map(row => {
        const flag = row.querySelector('.check-flag');
        const values = [...row.cells].map(cell => cell.textContent.trim());
        return { Comment: values[0], English: values[1], Category: values[2],
                 Confidence: parseFloat(values[3]), Check: flag ? 'Yes' : '' };
    });
    const link = document.createElement('a');
    link.href = URL.createObjectURL(resultsCsvBlob(data, columns));
    link.download = 'aidstack-sample-result.csv';
    link.click();
    setTimeout(() => URL.revokeObjectURL(link.href), 1000);
});

document.querySelector('[data-open-workspace]').addEventListener('click', () => {
    document.getElementById('get-started-btn').click();
    scrollTo(0, 0);
});
