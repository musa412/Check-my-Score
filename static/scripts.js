document.getElementById('studentForm')?.addEventListener('submit', async (e) => {
    e.preventDefault();
    const formData = new FormData(e.target);
    const response = await fetch('/api/check-student', {
        method: 'POST',
        headers: {'Content-Type': 'application/json'},
        body: JSON.stringify({
            name: formData.get('name'),
            email: formData.get('email'),
            student_code: formData.get('student_code')
        })
    });
    const result = await response.json();
    document.getElementById('result').innerText = result.message || JSON.stringify(result.data);
});

document.getElementById('uploadForm')?.addEventListener('submit', async (e) => {
    e.preventDefault();
    const formData = new FormData(e.target);
    const response = await fetch('/api/upload', {
        method: 'POST',
        body: formData
    });
    const result = await response.json();
    document.getElementById('uploadResult').innerText = result.message || result.error;
});
