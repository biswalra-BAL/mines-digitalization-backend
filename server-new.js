import express from 'express';
import multer from 'multer';
import axios from 'axios';
import fs from 'fs';
import path from 'path';
import { fileURLToPath } from 'url';
import xlsx from 'xlsx';
import cors from 'cors';
import { v4 as uuidv4 } from 'uuid';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const app = express();
app.use(cors());
app.use(express.json());

const upload = multer({ dest: 'uploads/' });

const TEMPLATES_DIR = path.join(__dirname, 'generated_forms');
const TEMPLATES_FILE = path.join(__dirname, 'templates.json');
const SCHEMAS_FILE = path.join(__dirname, 'schemas.json');

// Ensure directories exist
if (!fs.existsSync(TEMPLATES_DIR)) fs.mkdirSync(TEMPLATES_DIR, { recursive: true });

// Define database schemas for different templates
const DB_SCHEMAS = {
  'biomedical_waste': {
    tableName: 'kpi_env_biomedical_waste_data',
    fields: [
      { name: 'DATE', type: 'date', required: true, label: 'Date' },
      { name: 'MONTH', type: 'varchar(20)', required: true, label: 'Month' },
      { name: 'CONTAINER_TYPE', type: 'varchar(20)', required: true, label: 'Container Type' },
      { name: 'WASTE_CATEGORY', type: 'varchar(100)', required: true, label: 'Waste Category' },
      { name: 'ACTION_TYPE', type: 'varchar(20)', required: true, label: 'Action Type' },
      { name: 'WEIGHT_GRAMS', type: 'decimal(10,3)', required: false, label: 'Weight (Grams)' },
      { name: 'DEPARTMENT', type: 'varchar(100)', required: false, label: 'Department' },
      { name: 'CONTAINER_DESCRIPTION', type: 'varchar(255)', required: false, label: 'Container Description' }
    ],
    primaryKey: ['DATE', 'CONTAINER_TYPE', 'MONTH']
  }
};

// Initialize schemas file
if (!fs.existsSync(SCHEMAS_FILE)) {
  fs.writeFileSync(SCHEMAS_FILE, JSON.stringify(DB_SCHEMAS, null, 2));
}

// Utility to save template metadata
function saveTemplateEntry(id, filename, filepath, schemaKey) {
  let templates = [];
  if (fs.existsSync(TEMPLATES_FILE)) {
    templates = JSON.parse(fs.readFileSync(TEMPLATES_FILE));
  }
  templates.push({ 
    id, 
    filename, 
    filepath, 
    schemaKey,
    createdAt: new Date().toISOString() 
  });
  fs.writeFileSync(TEMPLATES_FILE, JSON.stringify(templates, null, 2));
}

// Detect schema from Excel file
function detectSchemaFromExcel(columns) {
  // Match columns with available schemas
  for (const [schemaKey, schema] of Object.entries(DB_SCHEMAS)) {
    const schemaFields = schema.fields.map(f => f.name.toLowerCase());
    const excelColumns = columns.map(c => c.toUpperCase());
    
    // Check if columns match schema fields (at least 70% match)
    const matchCount = excelColumns.filter(col => 
      schemaFields.includes(col.toLowerCase())
    ).length;
    
    if (matchCount >= schemaFields.length * 0.7) {
      return schemaKey;
    }
  }
  
  return null;
}

// Generate HTML form from schema
async function generateFormFromSchema(schema, schemaKey) {
  const prompt = `Generate a complete, standalone HTML file with embedded CSS and JavaScript for a data entry form based on this database schema:

Table: ${schema.tableName}
Primary Keys: ${schema.primaryKey.join(', ')}

Fields:
${schema.fields.map(f => `- ${f.name} (${f.type})${f.required ? ' [REQUIRED]' : ' [OPTIONAL]'}: ${f.label}`).join('\n')}

Requirements:
1. Create a professional form with proper labels matching the field labels above
2. Use appropriate HTML5 input types:
   - date fields → <input type="date">
   - varchar fields → <input type="text"> with maxlength based on schema
   - decimal fields → <input type="number" step="0.001">
3. Mark required fields with asterisk (*) and HTML5 required attribute
4. Add input validation:
   - Respect maxlength from varchar definitions
   - Validate decimal precision for decimal fields
   - Ensure date format is YYYY-MM-DD
5. Style with modern, professional CSS:
   - Clean layout with proper spacing
   - Responsive design (mobile-friendly)
   - Pleasant color scheme (use blues/greens)
   - Clear visual hierarchy
   - Highlight required fields
6. Add a submit button that:
   - Validates all required fields
   - Shows field names in UPPERCASE matching database columns
   - Displays entered data in JSON format in an alert
   - Prevents actual form submission
7. Add a "Clear Form" button to reset all fields
8. Include helpful placeholder text for each field
9. Group related fields visually (use fieldsets if appropriate)
10. Add a title showing the form purpose: "${schema.tableName.replace(/_/g, ' ').toUpperCase()}"

Return ONLY the complete HTML code starting with <!DOCTYPE html>, no explanations or markdown code blocks.`;

  const response = await axios.post(
    'https://api.anthropic.com/v1/messages',
    {
      model: 'claude-sonnet-4-20250514',
      max_tokens: 4000,
      messages: [{ role: 'user', content: prompt }]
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
  formCode = formCode.replace(/```html\n?/g, '').replace(/```\n?/g, '').trim();
  
  return formCode;
}

// Upload Excel and generate form based on schema
app.post('/upload-template', upload.single('file'), async (req, res) => {
  try {
    if (!req.file) return res.status(400).json({ error: 'No template file uploaded' });

    const { schemaKey } = req.body; // Optional: client can specify schema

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

    // Read Excel file to validate structure
    const workbook = xlsx.readFile(req.file.path);
    const sheetName = workbook.SheetNames[0];
    const sheetData = xlsx.utils.sheet_to_json(workbook.Sheets[sheetName]);

    if (!sheetData.length) throw new Error('Excel sheet is empty');

    const columns = Object.keys(sheetData[0]);
    console.log('Excel columns:', columns);

    // Determine schema to use
    let selectedSchemaKey = schemaKey;
    if (!selectedSchemaKey) {
      selectedSchemaKey = detectSchemaFromExcel(columns);
      if (!selectedSchemaKey) {
        fs.unlinkSync(req.file.path);
        return res.status(400).json({ 
          error: 'Could not match Excel columns to any known schema',
          availableSchemas: Object.keys(DB_SCHEMAS),
          detectedColumns: columns
        });
      }
    }

    const schema = DB_SCHEMAS[selectedSchemaKey];
    if (!schema) {
      fs.unlinkSync(req.file.path);
      return res.status(400).json({ 
        error: 'Invalid schema key',
        availableSchemas: Object.keys(DB_SCHEMAS)
      });
    }

    console.log(`Using schema: ${selectedSchemaKey}`);

    // Generate form using Claude
    const formCode = await generateFormFromSchema(schema, selectedSchemaKey);

    const formId = uuidv4();
    const htmlFileName = `${formId}.html`;
    const htmlFilePath = path.join(TEMPLATES_DIR, htmlFileName);
    
    fs.writeFileSync(htmlFilePath, formCode, 'utf-8');
    console.log('Form generated successfully:', htmlFilePath);

    // Save metadata
    saveTemplateEntry(formId, req.file.originalname, htmlFilePath, selectedSchemaKey);

    // Clean up uploaded Excel file
    fs.unlinkSync(req.file.path);

    res.json({ 
      success: true,
      formId, 
      schemaKey: selectedSchemaKey,
      tableName: schema.tableName,
      formPath: htmlFilePath, 
      formUrl: `/form/${formId}`,
      message: 'Form generated successfully based on database schema'
    });
  } catch (err) {
    console.error('Error details:', err.response?.data || err.message);
    
    if (req.file && fs.existsSync(req.file.path)) {
      fs.unlinkSync(req.file.path);
    }

    res.status(500).json({ 
      error: 'Form generation failed', 
      details: err.response?.data?.error?.message || err.message 
    });
  }
});

// Serve form by ID
app.get('/form/:id', (req, res) => {
  if (!fs.existsSync(TEMPLATES_FILE)) return res.status(404).send('Form not found');

  const templates = JSON.parse(fs.readFileSync(TEMPLATES_FILE));
  const template = templates.find(t => t.id === req.params.id);

  if (!template || !fs.existsSync(template.filepath)) {
    return res.status(404).send('Form not found');
  }

  res.sendFile(path.resolve(template.filepath));
});

// Get all templates
app.get('/templates', (req, res) => {
  if (!fs.existsSync(TEMPLATES_FILE)) return res.json([]);
  const templates = JSON.parse(fs.readFileSync(TEMPLATES_FILE));
  res.json(templates);
});

// Get available schemas
app.get('/schemas', (req, res) => {
  res.json(DB_SCHEMAS);
});

// Add new schema
app.post('/schemas', (req, res) => {
  try {
    const { key, schema } = req.body;
    
    if (!key || !schema) {
      return res.status(400).json({ error: 'Schema key and definition required' });
    }

    const schemas = JSON.parse(fs.readFileSync(SCHEMAS_FILE));
    schemas[key] = schema;
    fs.writeFileSync(SCHEMAS_FILE, JSON.stringify(schemas, null, 2));

    // Update in-memory schemas
    DB_SCHEMAS[key] = schema;

    res.json({ success: true, message: 'Schema added successfully' });
  } catch (err) {
    res.status(500).json({ error: 'Failed to add schema', details: err.message });
  }
});

// Delete template
app.delete('/templates/:id', (req, res) => {
  try {
    if (!fs.existsSync(TEMPLATES_FILE)) {
      return res.status(404).json({ error: 'No templates found' });
    }

    let templates = JSON.parse(fs.readFileSync(TEMPLATES_FILE));
    const template = templates.find(t => t.id === req.params.id);

    if (!template) {
      return res.status(404).json({ error: 'Template not found' });
    }

    if (fs.existsSync(template.filepath)) {
      fs.unlinkSync(template.filepath);
    }

    templates = templates.filter(t => t.id !== req.params.id);
    fs.writeFileSync(TEMPLATES_FILE, JSON.stringify(templates, null, 2));

    res.json({ success: true, message: 'Template deleted successfully' });
  } catch (err) {
    res.status(500).json({ error: 'Failed to delete template', details: err.message });
  }
});

// Health check
app.get('/health', (req, res) => {
  res.json({ 
    status: 'ok', 
    timestamp: new Date().toISOString(),
    availableSchemas: Object.keys(DB_SCHEMAS)
  });
});

const PORT = 4001;
app.listen(PORT, () => {
  console.log(`Server running at http://localhost:${PORT}`);
  console.log('Available schemas:', Object.keys(DB_SCHEMAS).join(', '));
  console.log('Set ANTHROPIC_API_KEY environment variable');
});