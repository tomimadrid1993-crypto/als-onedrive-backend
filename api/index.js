const express = require('express');
const cors = require('cors');
const axios = require('axios');

const app = express();
app.use(cors());
app.use(express.json({ limit: '50mb' }));

// Config from environment variables
const TENANT_ID = process.env.AZURE_TENANT_ID || 'ca726b4b-79f6-4ff0-9127-42ec7ce7b1ae';
const CLIENT_ID = process.env.AZURE_CLIENT_ID || '8f7219e1-3d0b-4a4e-ad6f-eaff0798d0ac';
const CLIENT_SECRET = process.env.AZURE_CLIENT_SECRET || '-2o8Q~qDW57IEXuxZKdZ-_RwujYvQNMD9PtQvbF4';
const FILE_NAME = 'Avance de siembra y cosecha 26-27.xlsx';

// Obtener token de acceso con credentials flow
async function getAccessToken() {
  try {
    const response = await axios.post(
      `https://login.microsoftonline.com/${TENANT_ID}/oauth2/v2.0/token`,
      {
        client_id: CLIENT_ID,
        client_secret: CLIENT_SECRET,
        scope: 'https://graph.microsoft.com/.default',
        grant_type: 'client_credentials'
      }
    );
    return response.data.access_token;
  } catch (error) {
    console.error('Error getting token:', error.response?.data || error.message);
    throw error;
  }
}

// Buscar archivo en OneDrive
async function findFileInOneDrive(token, driveId) {
  try {
    const response = await axios.get(
      `https://graph.microsoft.com/v1.0/drives/${driveId}/root/children`,
      {
        headers: { Authorization: `Bearer ${token}` },
        params: { $filter: `name eq '${FILE_NAME}'` }
      }
    );
    return response.data.value[0] || null;
  } catch (error) {
    console.error('Error finding file:', error.message);
    return null;
  }
}

// Crear o actualizar archivo en OneDrive
async function uploadFileToOneDrive(token, driveId, fileName, fileContent) {
  try {
    // Convertir base64 a Buffer
    const buffer = Buffer.from(fileContent, 'base64');
    
    // Buscar archivo existente
    const existingFile = await findFileInOneDrive(token, driveId);
    
    if (existingFile) {
      // Actualizar archivo existente
      const response = await axios.put(
        `https://graph.microsoft.com/v1.0/drives/${driveId}/items/${existingFile.id}/content`,
        buffer,
        {
          headers: {
            Authorization: `Bearer ${token}`,
            'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
          }
        }
      );
      return { success: true, action: 'updated', fileId: existingFile.id };
    } else {
      // Crear archivo nuevo
      const response = await axios.put(
        `https://graph.microsoft.com/v1.0/drives/${driveId}/root:/${fileName}:/content`,
        buffer,
        {
          headers: {
            Authorization: `Bearer ${token}`,
            'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
          }
        }
      );
      return { success: true, action: 'created', fileId: response.data.id };
    }
  } catch (error) {
    console.error('Error uploading file:', error.response?.data || error.message);
    throw error;
  }
}

// Endpoint: Sincronizar a OneDrive
app.post('/api/sync', async (req, res) => {
  try {
    const { excelBase64, userEmail } = req.body;
    
    if (!excelBase64) {
      return res.status(400).json({ error: 'Excel data required' });
    }

    // Obtener token
    const token = await getAccessToken();
    
    // Obtener info del usuario (para acceder a su OneDrive)
    const userResponse = await axios.get(
      'https://graph.microsoft.com/v1.0/me/drive',
      {
        headers: { Authorization: `Bearer ${token}` }
      }
    );
    const driveId = userResponse.data.id;
    
    // Subir archivo
    const result = await uploadFileToOneDrive(token, driveId, FILE_NAME, excelBase64);
    
    res.json({
      success: true,
      message: `Excel ${result.action} en OneDrive correctamente`,
      action: result.action
    });
  } catch (error) {
    res.status(500).json({
      error: 'Error en sincronización',
      details: error.message
    });
  }
});

// Health check
app.get('/api/health', (req, res) => {
  res.json({ status: 'ok' });
});

// Vercel serverless function
module.exports = app;