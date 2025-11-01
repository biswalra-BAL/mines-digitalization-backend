import 'dotenv/config';
import express from 'express';
import multer from 'multer';
import axios from 'axios';
import fs from 'fs';
import path from 'path';
import { fileURLToPath } from 'url';
import xlsx from 'xlsx';
import cors from 'cors';
import { v4 as uuidv4 } from 'uuid';
import mysql from 'mysql2/promise';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const app = express();
app.use(cors());
app.use(express.json());

// Serve static frontend files
app.use(express.static(path.join(__dirname, 'public')));

const upload = multer({ dest: 'uploads/' });

const TEMPLATES_DIR = path.join(__dirname, 'generated_forms');
const TEMPLATES_FILE = path.join(__dirname, 'templates.json');

// Ensure the directory exists
if (!fs.existsSync(TEMPLATES_DIR)) fs.mkdirSync(TEMPLATES_DIR, { recursive: true });

// MySQL connection pool
const pool = mysql.createPool({
  host: process.env.DB_HOST || 'localhost',
  user: process.env.DB_USER || 'root',
  password: process.env.DB_PASSWORD || 'your_password',
  database: process.env.DB_NAME || 'form_data',
  waitForConnections: true,
  connectionLimit: 10,
  queueLimit: 0
});

// Test database connection
pool.getConnection()
  .then(conn => {
    console.log('✅ MySQL connected successfully');
    conn.release();
  })
  .catch(err => {
    console.error('❌ MySQL connection failed:', err.message);
  });

// Utility to save template metadata
function saveTemplateEntry(id, filename, filepath, tableName, columns) {
  let templates = [];
  if (fs.existsSync(TEMPLATES_FILE)) {
    templates = JSON.parse(fs.readFileSync(TEMPLATES_FILE));
  }
  templates.push({ 
    id, 
    filename, 
    filepath, 
    tableName,
    columns,
    createdAt: new Date().toISOString() 
  });
  fs.writeFileSync(TEMPLATES_FILE, JSON.stringify(templates, null, 2));
}

// Create MySQL table dynamically based on Excel columns
async function createTableFromColumns(tableName, columns) {
  try {
    // Sanitize table name
    const sanitizedTableName = tableName.replace(/[^a-zA-Z0-9_]/g, '_');
    
    // Create columns definition with better types
    const columnDefs = columns.map(col => {
      const sanitizedCol = col.replace(/[^a-zA-Z0-9_]/g, '_');
      // Use MEDIUMTEXT for potentially long fields
      return `\`${sanitizedCol}\` MEDIUMTEXT`;
    }).join(', ');

    const createTableSQL = `
      CREATE TABLE IF NOT EXISTS \`${sanitizedTableName}\` (
        id INT AUTO_INCREMENT PRIMARY KEY,
        ${columnDefs},
        created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
        updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP
      )
    `;

    await pool.execute(createTableSQL);
    console.log(`✅ Table created: ${sanitizedTableName}`);
    return sanitizedTableName;
  } catch (err) {
    console.error('Error creating table:', err);
    throw err;
  }
}

// Determine field type based on field name
function getFieldType(fieldName) {
  const lowerField = fieldName.toLowerCase();
  
  if (lowerField.includes('email')) return 'email';
  if (lowerField.includes('phone') || lowerField.includes('mobile')) return 'tel';
  if (lowerField.includes('date')) return 'date';
  if (lowerField.includes('url') || lowerField.includes('link')) return 'url';
  if (lowerField.includes('number') || lowerField.includes('count') || lowerField.includes('quantity')) return 'number';
  
  // Large text fields
  if (lowerField.includes('description') || 
      lowerField.includes('challenge') || 
      lowerField.includes('remark') || 
      lowerField.includes('suggestion') ||
      lowerField.includes('comment') ||
      lowerField.includes('task') ||
      lowerField.includes('flow') ||
      lowerField.includes('indicator') ||
      lowerField.includes('opportunities')) {
    return 'textarea';
  }
  
  return 'text';
}

// Upload Excel, generate web form using Claude
app.post('/upload-template', upload.single('file'), async (req, res) => {
  try {
    if (!req.file) return res.status(400).json({ error: 'No template file uploaded' });

    // Read existing templates
    let templates = [];
    if (fs.existsSync(TEMPLATES_FILE)) {
      templates = JSON.parse(fs.readFileSync(TEMPLATES_FILE));
    }

    // Check for duplicate template name
    const existingTemplate = templates.find(t => t.filename === req.file.originalname);
    if (existingTemplate) {
      fs.unlinkSync(req.file.path);
      return res.status(400).json({ error: 'Template with this name already exists' });
    }

    // 1️⃣ Read Excel file
    const workbook = xlsx.readFile(req.file.path);
    const sheetName = workbook.SheetNames[0];
    const sheetData = xlsx.utils.sheet_to_json(workbook.Sheets[sheetName]);

    if (!sheetData.length) throw new Error('Excel sheet is empty');

    // 2️⃣ Get columns from Excel
    const columns = Object.keys(sheetData[0]);
    const sampleRow = sheetData[0];

    console.log('Generating form for columns:', columns);

    // 3️⃣ Create MySQL table
    const tableName = `form_${uuidv4().replace(/-/g, '_')}`;
    await createTableFromColumns(tableName, columns);

    // 4️⃣ Generate form ID
    const formId = uuidv4();

    // 5️⃣ Prepare field information for better form generation
    const fieldDetails = columns.map(col => {
      return {
        name: col,
        type: getFieldType(col),
        sample: sampleRow[col]
      };
    });

    // 6️⃣ Send prompt to Claude Messages API with enhanced instructions
    const response = await axios.post(
      'https://api.anthropic.com/v1/messages',
      {
        model: 'claude-sonnet-4-20250514',
        max_tokens: 8000,
        messages: [
          {
            role: 'user',
            content: `Generate a complete, standalone HTML file with embedded CSS and JavaScript for a professional data entry form.

IMPORTANT: Use the EXACT field names provided below (case-sensitive and with exact spacing/punctuation).

Form Title: ${req.file.originalname.replace('.xlsx', '')}

Fields to include (use these EXACT names):
${fieldDetails.map((field, idx) => `${idx + 1}. "${field.name}" - Type: ${field.type} - Sample: "${field.sample}"`).join('\n')}

Requirements:
1. FIELD NAMES: Use the EXACT field names as provided above (case-sensitive, preserve spaces and special characters)
2. FORM LAYOUT: 
   - Use a clean, professional design with a card-based layout
   - Add proper section headers if the form has many fields
   - For forms with 10+ fields, organize them in logical sections
3. FIELD TYPES:
   - Text inputs for short fields
   - Textarea (4-5 rows) for: descriptions, challenges, remarks, suggestions, comments, tasks, flows
   - Email type for email fields
   - Number type for numeric fields
   - Select dropdowns for fields with limited options (if obvious from field name)
4. STYLING:
   - Modern CSS with a professional color scheme (blue/green tones)
   - Responsive design (mobile-friendly)
   - Proper spacing between fields (margin-bottom: 20px)
   - Box shadows on the form container
   - Hover effects on inputs
   - Clear visual hierarchy
5. VALIDATION:
   - Mark all fields as required
   - Add appropriate HTML5 validation
   - Show clear error messages
6. SUBMISSION:
   - On submit, send POST request to: http://localhost:4001/submit-form/${formId}
   - Content-Type: application/json
   - Include loading state on submit button
   - Show success message with green styling after successful submission
   - Show error message with red styling if submission fails
   - Clear form after successful submission
   - Disable submit button during submission
7. UX ENHANCEMENTS:
   - Add a progress indicator for long forms
   - Add helpful placeholder text
   - Add field descriptions where appropriate
   - Use proper labels with for attributes
   - Add "Required" indicators (*)

CRITICAL: Return ONLY the complete HTML code starting with <!DOCTYPE html>. No markdown code blocks, no explanations, just pure HTML.`
          }
        ]
      },
      {
        headers: {
          'x-api-key': process.env.ANTHROPIC_API_KEY,
          'anthropic-version': '2023-06-01',
          'Content-Type': 'application/json',
        },
      }
    );

    let formCode = response.data.content[0].text;

    // Clean up response if it contains markdown code blocks
    formCode = formCode.replace(/```html\n?/g, '').replace(/```\n?/g, '').trim();

    // 7️⃣ Save generated form as HTML file
    const htmlFileName = `${formId}.html`;
    const htmlFilePath = path.join(TEMPLATES_DIR, htmlFileName);
    fs.writeFileSync(htmlFilePath, formCode, 'utf-8');

    console.log('Form generated successfully:', htmlFilePath);

    // 8️⃣ Save metadata
    saveTemplateEntry(formId, req.file.originalname, htmlFilePath, tableName, columns);

    // 9️⃣ Clean up uploaded Excel file
    fs.unlinkSync(req.file.path);

    res.json({ 
      success: true,
      formId, 
      tableName,
      formPath: htmlFilePath, 
      formUrl: `/form/${formId}`,
      message: 'Form generated successfully',
      fieldCount: columns.length
    });
  } catch (err) {
    console.error('Error details:', err.response?.data || err.message);
    
    // Clean up uploaded file if it exists
    if (req.file && fs.existsSync(req.file.path)) {
      fs.unlinkSync(req.file.path);
    }

    res.status(500).json({ 
      error: 'Form generation failed', 
      details: err.response?.data?.error?.message || err.message 
    });
  }
});

// Submit form data to MySQL
app.post('/submit-form/:formId', async (req, res) => {
  try {
    const { formId } = req.params;
    const formData = req.body;

    // Find template
    if (!fs.existsSync(TEMPLATES_FILE)) {
      return res.status(404).json({ error: 'Form not found' });
    }

    const templates = JSON.parse(fs.readFileSync(TEMPLATES_FILE));
    const template = templates.find(t => t.id === formId);

    if (!template) {
      return res.status(404).json({ error: 'Form not found' });
    }

    // Prepare data for insertion
    const columns = template.columns.map(col => col.replace(/[^a-zA-Z0-9_]/g, '_'));
    const values = columns.map(col => {
      // Find the original column name (before sanitization)
      const originalCol = template.columns.find(c => c.replace(/[^a-zA-Z0-9_]/g, '_') === col);
      return formData[originalCol] || formData[col] || null;
    });

    const placeholders = columns.map(() => '?').join(', ');
    const columnNames = columns.map(col => `\`${col}\``).join(', ');

    const insertSQL = `INSERT INTO \`${template.tableName}\` (${columnNames}) VALUES (${placeholders})`;

    await pool.execute(insertSQL, values);

    console.log(`✅ Data inserted into ${template.tableName}`);

    res.json({ 
      success: true, 
      message: 'Data saved successfully',
      tableName: template.tableName
    });
  } catch (err) {
    console.error('Error saving form data:', err);
    res.status(500).json({ 
      error: 'Failed to save data', 
      details: err.message 
    });
  }
});

// Get all submissions for a specific form
app.get('/submissions/:formId', async (req, res) => {
  try {
    const { formId } = req.params;

    if (!fs.existsSync(TEMPLATES_FILE)) {
      return res.status(404).json({ error: 'Form not found' });
    }

    const templates = JSON.parse(fs.readFileSync(TEMPLATES_FILE));
    const template = templates.find(t => t.id === formId);

    if (!template) {
      return res.status(404).json({ error: 'Form not found' });
    }

    const [rows] = await pool.execute(`SELECT * FROM \`${template.tableName}\` ORDER BY created_at DESC`);

    res.json({ 
      success: true, 
      data: rows,
      count: rows.length,
      tableName: template.tableName
    });
  } catch (err) {
    console.error('Error fetching submissions:', err);
    res.status(500).json({ 
      error: 'Failed to fetch submissions', 
      details: err.message 
    });
  }
});

// Serve saved form via /form/:id
app.get('/form/:id', (req, res) => {
  if (!fs.existsSync(TEMPLATES_FILE)) return res.status(404).send('Form not found');

  const templates = JSON.parse(fs.readFileSync(TEMPLATES_FILE));
  const template = templates.find(t => t.id === req.params.id);

  if (!template || !fs.existsSync(template.filepath)) {
    return res.status(404).send('Form not found');
  }

  res.sendFile(path.resolve(template.filepath));
});

// Fetch all templates
app.get('/templates', (req, res) => {
  if (!fs.existsSync(TEMPLATES_FILE)) return res.json([]);
  const templates = JSON.parse(fs.readFileSync(TEMPLATES_FILE));
  res.json(templates);
});

// Delete a template
app.delete('/templates/:id', async (req, res) => {
  try {
    if (!fs.existsSync(TEMPLATES_FILE)) {
      return res.status(404).json({ error: 'No templates found' });
    }

    let templates = JSON.parse(fs.readFileSync(TEMPLATES_FILE));
    const template = templates.find(t => t.id === req.params.id);

    if (!template) {
      return res.status(404).json({ error: 'Template not found' });
    }

    // Delete the MySQL table
    if (template.tableName) {
      try {
        await pool.execute(`DROP TABLE IF EXISTS \`${template.tableName}\``);
        console.log(`✅ Table deleted: ${template.tableName}`);
      } catch (err) {
        console.error('Error deleting table:', err);
      }
    }

    // Delete the HTML file
    if (fs.existsSync(template.filepath)) {
      fs.unlinkSync(template.filepath);
    }

    // Remove from templates array
    templates = templates.filter(t => t.id !== req.params.id);
    fs.writeFileSync(TEMPLATES_FILE, JSON.stringify(templates, null, 2));

    res.json({ success: true, message: 'Template deleted successfully' });
  } catch (err) {
    res.status(500).json({ error: 'Failed to delete template', details: err.message });
  }
});

// Health check endpoint
app.get('/health', (req, res) => {
  res.json({ status: 'ok', timestamp: new Date().toISOString() });
});

const PORT = 4001;
app.listen(PORT, () => {
  console.log(`🚀 Server running at http://localhost:${PORT}`);
  console.log('📝 Make sure to set ANTHROPIC_API_KEY environment variable');
  console.log('🗄️  MySQL Database:', process.env.DB_NAME || 'form_data');
});
