// Netlify-deployable Express server
// Make.com calls this webhook → generates tailored DOCX → returns base64
const express = require('express');
const { generateDocx } = require('./generate_docx');
const app = express();
app.use(express.json({ limit: '2mb' }));

app.post('/generate-resume', async (req, res) => {
  try {
    const base64Docx = await generateDocx(req.body);
    res.json({ success: true, docx_base64: base64Docx });
  } catch (err) {
    res.status(500).json({ success: false, error: err.message });
  }
});

app.get('/health', (req, res) => res.json({ status: 'ok' }));

const PORT = process.env.PORT || 3000;
app.listen(PORT, () => console.log(`Running on port ${PORT}`));
