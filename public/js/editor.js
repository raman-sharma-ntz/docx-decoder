tinymce.init({
  selector: '#editor',
  height: 500,
  menubar: true,
  plugins: 'lists link image table code',
  toolbar:
    'undo redo | formatselect | bold italic | alignleft aligncenter alignright | bullist numlist | code',
});

async function loadVersions() {
  const res = await fetch(
    `/docx/versions?tempDir=${encodeURIComponent(tempDir)}`
  );
  const versions = await res.json();
  const list = document.getElementById('versionsList');
  list.innerHTML = '';
  versions.forEach((v) => {
    const div = document.createElement('div');
    div.className = 'border rounded p-2 bg-gray-50';
    div.innerHTML = `<b>${new Date(
      v.timestamp
    ).toLocaleString()}</b><br><small>${v.summary}</small>`;
    list.appendChild(div);
  });
}

document.getElementById('saveForm').addEventListener('submit', async (e) => {
  e.preventDefault();
  const content = tinymce.get('editor').getContent();
  const res = await fetch('/docx/save', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ tempDir, content }),
  });
  const data = await res.json();
  if (data.success) {
    alert('Version saved!');
    loadVersions();
  }
});

loadVersions();
