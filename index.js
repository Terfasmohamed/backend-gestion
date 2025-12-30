const express = require('express');
const cors = require('cors');
const { google } = require('googleapis');

const app = express();

app.use(cors({
  origin: '*',
  methods: ['GET', 'POST', 'PUT', 'DELETE'],
  allowedHeaders: ['Content-Type']
}));

app.use(express.json());

const spreadsheetId = '1EA3afTH28mJgCQnpKzlz8wWOmmz1kYSr8Cgg4H9EtVg';

app.get('/api/test', (req, res) => {
  res.json({ status: 'OK', message: 'Serveur opérationnel' });
});

async function getSheetsClient() {
  try {
    const auth = new google.auth.GoogleAuth({
      keyFile: 'credentials.json',
      scopes: ['https://www.googleapis.com/auth/spreadsheets'],
    });
    const client = await auth.getClient();
    return google.sheets({ version: 'v4', auth: client });
  } catch (error) {
    console.error('❌ Erreur authentification Google:', error.message);
    throw new Error('Impossible de se connecter à Google Sheets');
  }
}

// Fonction pour calculer le total des avances d'un employé
async function calculateEmployeeAdvancesTotal(employeeId) {
  try {
    const googleSheets = await getSheetsClient();
    
    const advancesResponse = await googleSheets.spreadsheets.values.get({
      spreadsheetId,
      range: 'AVANCES!A2:D',
    });
    
    const advancesRows = advancesResponse.data.values || [];
    let total = 0;
    
    advancesRows.forEach(row => {
      if (row[1] === employeeId && row[3]) {
        const amount = parseFloat(String(row[3]).replace(/\s/g, '').replace(',', '.'));
        if (!isNaN(amount)) total += amount;
      }
    });
    
    return total;
  } catch (error) {
    console.error('❌ Erreur calculateEmployeeAdvancesTotal:', error.message);
    return 0;
  }
}

// Fonction pour calculer le total des bons d'un type
async function calculateTypeBonsTotal(typeName) {
  try {
    const googleSheets = await getSheetsClient();
    
    const bonsResponse = await googleSheets.spreadsheets.values.get({
      spreadsheetId,
      range: 'BONS!A2:H',
    });
    
    const bonsRows = bonsResponse.data.values || [];
    let totalBons = 0;
    
    bonsRows.forEach(row => {
      if (row[1] === typeName) {
        totalBons += parseFloat(String(row[3] || '0').replace(/\s/g, '').replace(',', '.')) || 0;
      }
    });
    
    return totalBons;
  } catch (error) {
    console.error('❌ Erreur calculateTypeBonsTotal:', error.message);
    return 0;
  }
}

// Fonction pour calculer les détails complets d'un type
async function calculateTypeDetails(typeName) {
  try {
    const googleSheets = await getSheetsClient();
    
    // 1. Calculer les totaux des bons
    const bonsResponse = await googleSheets.spreadsheets.values.get({
      spreadsheetId,
      range: 'BONS!A2:H',
    });
    
    const bonsRows = bonsResponse.data.values || [];
    let totalBons = 0, totalVerse = 0, totalReste = 0;
    
    bonsRows.forEach(row => {
      if (row[1] === typeName) {
        totalBons += parseFloat(String(row[3] || '0').replace(/\s/g, '').replace(',', '.')) || 0;
        totalVerse += parseFloat(String(row[4] || '0').replace(/\s/g, '').replace(',', '.')) || 0;
        totalReste += parseFloat(String(row[5] || '0').replace(/\s/g, '').replace(',', '.')) || 0;
      }
    });
    
    const resteAPayer = totalReste;
    
    // 2. Calculer le total des employés avec ce type
    const employeesResponse = await googleSheets.spreadsheets.values.get({
      spreadsheetId,
      range: 'EMPLOYES!A2:E',
    });
    
    const employeesRows = employeesResponse.data.values || [];
    let totalEmployees = 0;
    let totalNetAPayer = 0;
    
    employeesRows.forEach(row => {
      const employeeType = row[3] || '';
      if (employeeType === typeName) {
        const employeeTotal = parseFloat(String(row[2] || '0').replace(/\s/g, '').replace(',', '.')) || 0;
        const employeeNetAPayer = parseFloat(String(row[4] || '0').replace(/\s/g, '').replace(',', '.')) || 0;
        
        totalEmployees += employeeTotal;
        totalNetAPayer += employeeNetAPayer;
      }
    });
    
    // 3. Total du type = bons + net à payer des employés
    const totalType = totalBons + totalNetAPayer;
    
    // 4. Total payé = versements + avances employés
    const totalPaye = totalVerse + totalEmployees;
    
    return {
      totalBons,
      totalVerse,
      resteAPayer,
      totalEmployees,
      totalNetAPayer,
      totalType,
      totalPaye
    };
  } catch (error) {
    console.error('❌ Erreur calculateTypeDetails:', error.message);
    throw error;
  }
}

// Fonction mise à jour pour mettre à jour le total d'un type dans TYPES
async function updateTypeTotal(typeName) {
  try {
    console.log(`📊 Mise à jour du total pour le type: ${typeName}`);
    const googleSheets = await getSheetsClient();
    
    const details = await calculateTypeDetails(typeName);
    
    // Mettre à jour dans TYPES
    const typesResponse = await googleSheets.spreadsheets.values.get({
      spreadsheetId,
      range: 'TYPES!A2:I',
    });
    
    const typesRows = typesResponse.data.values || [];
    let rowIndex = -1;
    
    typesRows.forEach((row, index) => {
      if (row[0] === typeName) rowIndex = index + 2;
    });
    
    if (rowIndex !== -1) {
      await googleSheets.spreadsheets.values.update({
        spreadsheetId,
        range: `TYPES!C${rowIndex}:I${rowIndex}`,
        valueInputOption: 'USER_ENTERED',
        resource: { values: [[
          details.totalBons,
          details.totalVerse,
          details.resteAPayer,
          details.totalEmployees,
          details.totalType,
          details.totalPaye,
          details.totalNetAPayer
        ]] },
      });
      console.log(`✅ Total type mis à jour: Bons=${details.totalBons}, Versé=${details.totalVerse}, Reste=${details.resteAPayer}, Employés=${details.totalEmployees}, Total=${details.totalType}, Payé=${details.totalPaye}, Net à payer=${details.totalNetAPayer}`);
    }
    
    return details;
  } catch (error) {
    console.error('❌ Erreur updateTypeTotal:', error.message);
    throw error;
  }
}

async function updateFournisseurTotal(fournisseurId) {
  try {
    console.log(`📊 Mise à jour du total pour fournisseur: ${fournisseurId}`);
    const googleSheets = await getSheetsClient();
    
    // Récupérer le nom du fournisseur
    const fourResponse = await googleSheets.spreadsheets.values.get({
      spreadsheetId,
      range: 'FOURNISSEURS!A2:E',
    });
    
    const fourRows = fourResponse.data.values || [];
    const fournisseur = fourRows.find(row => row[0] === fournisseurId);
    const fournisseurNom = fournisseur ? fournisseur[1] : '';
    
    const bonsResponse = await googleSheets.spreadsheets.values.get({
      spreadsheetId,
      range: 'BONS!A2:H',
    });
    
    const bonsRows = bonsResponse.data.values || [];
    let totalBons = 0, totalVerse = 0, totalReste = 0;
    
    bonsRows.forEach(row => {
      if (row[7] === fournisseurId) {
        totalBons += parseFloat(String(row[3] || '0').replace(/\s/g, '').replace(',', '.')) || 0;
        totalVerse += parseFloat(String(row[4] || '0').replace(/\s/g, '').replace(',', '.')) || 0;
        totalReste += parseFloat(String(row[5] || '0').replace(/\s/g, '').replace(',', '.')) || 0;
      }
    });
    
    try {
      const paiementsResponse = await googleSheets.spreadsheets.values.get({
        spreadsheetId,
        range: 'PAYEMENT!A2:D',
      });
      
      const paiementsRows = paiementsResponse.data.values || [];
      paiementsRows.forEach(row => {
        if (row[1] === fournisseurNom) {
          const montant = parseFloat(String(row[2] || '0').replace(/\s/g, '').replace(',', '.')) || 0;
          totalVerse += montant;
          totalReste -= montant;
        }
      });
    } catch (err) {
      console.warn('⚠️ PAYEMENT non trouvée, ignorée');
    }
    
    let rowIndex = -1;
    
    fourRows.forEach((row, index) => {
      if (row[0] === fournisseurId) rowIndex = index + 2;
    });
    
    if (rowIndex !== -1) {
      await googleSheets.spreadsheets.values.update({
        spreadsheetId,
        range: `FOURNISSEURS!C${rowIndex}:E${rowIndex}`,
        valueInputOption: 'USER_ENTERED',
        resource: { values: [[totalBons, totalVerse, totalReste]] },
      });
      console.log(`✅ Total fournisseur mis à jour: ${totalBons} DA`);
    }
    
    return { totalBons, totalVerse, totalReste };
  } catch (error) {
    console.error('❌ Erreur updateFournisseurTotal:', error.message);
    throw error;
  }
}

async function updateEmployeeTotal(employeeId) {
  try {
    console.log(`📊 Mise à jour du total pour employé: ${employeeId}`);
    const googleSheets = await getSheetsClient();
    
    const total = await calculateEmployeeAdvancesTotal(employeeId);
    
    const employeesResponse = await googleSheets.spreadsheets.values.get({
      spreadsheetId,
      range: 'EMPLOYES!A2:E',
    });
    
    const employeesRows = employeesResponse.data.values || [];
    let rowIndex = -1;
    let employeeType = '';
    
    employeesRows.forEach((row, index) => {
      if (row[0] === employeeId) {
        rowIndex = index + 2;
        employeeType = row[3] || '';
      }
    });
    
    if (rowIndex !== -1) {
      await googleSheets.spreadsheets.values.update({
        spreadsheetId,
        range: `EMPLOYES!C${rowIndex}`,
        valueInputOption: 'USER_ENTERED',
        resource: { values: [[total]] },
      });
      console.log(`✅ Total employé mis à jour: ${total} DA`);
      
      // Mettre à jour le total du type si l'employé a un type
      if (employeeType) {
        await updateTypeTotal(employeeType);
      }
    }
    
    return total;
  } catch (error) {
    console.error('❌ Erreur updateEmployeeTotal:', error.message);
    throw error;
  }
}

// ========== PURCHASE TYPES ==========
app.get('/api/purchase-types', async (req, res) => {
  try {
    console.log('📥 GET /api/purchase-types');
    const googleSheets = await getSheetsClient();
    
    const response = await googleSheets.spreadsheets.values.get({
      spreadsheetId,
      range: 'TYPES!A2:I',
    });
    
    const rows = response.data.values || [];
    const types = rows.map((row) => ({
      name: row[0] || '',
      icon: row[1] || '📦',
      totalBons: parseFloat(String(row[2] || '0').replace(/\s/g, '').replace(',', '.')) || 0,
      totalVerse: parseFloat(String(row[3] || '0').replace(/\s/g, '').replace(',', '.')) || 0,
      resteAPayer: parseFloat(String(row[4] || '0').replace(/\s/g, '').replace(',', '.')) || 0,
      totalEmployees: parseFloat(String(row[5] || '0').replace(/\s/g, '').replace(',', '.')) || 0,
      totalType: parseFloat(String(row[6] || '0').replace(/\s/g, '').replace(',', '.')) || 0,
      totalPaye: parseFloat(String(row[7] || '0').replace(/\s/g, '').replace(',', '.')) || 0,
      totalNetAPayer: parseFloat(String(row[8] || '0').replace(/\s/g, '').replace(',', '.')) || 0
    })).filter(type => type.name);
    
    console.log(`✅ ${types.length} types récupérés`);
    res.json(types);
  } catch (error) {
    console.error('❌ Erreur GET purchase-types:', error.message);
    res.status(500).json({ error: error.message });
  }
});

app.post('/api/purchase-types', async (req, res) => {
  try {
    console.log('📤 POST /api/purchase-types', req.body);
    const { name, icon } = req.body;
    
    if (!name || name.trim() === '') {
      console.log('❌ Nom manquant');
      return res.status(400).json({ error: 'Le nom est requis' });
    }
    
    const googleSheets = await getSheetsClient();
    
    const existingTypes = await googleSheets.spreadsheets.values.get({
      spreadsheetId,
      range: 'TYPES!A2:A',
    });
    
    const existingNames = existingTypes.data.values || [];
    if (existingNames.some(row => row[0] === name.trim())) {
      console.log('❌ Type déjà existant');
      return res.status(400).json({ error: 'Ce type existe déjà' });
    }
    
    await googleSheets.spreadsheets.values.append({
      spreadsheetId,
      range: 'TYPES!A2:I',
      valueInputOption: 'USER_ENTERED',
      resource: { values: [[name.trim(), icon || '📦', 0, 0, 0, 0, 0, 0, 0]] },
    });
    
    console.log(`✅ Type ajouté: ${name}`);
    res.json({
      name: name.trim(),
      icon: icon || '📦',
      totalBons: 0,
      totalVerse: 0,
      resteAPayer: 0,
      totalEmployees: 0,
      totalType: 0,
      totalPaye: 0,
      totalNetAPayer: 0
    });
  } catch (error) {
    console.error('❌ Erreur POST purchase-types:', error.message);
    res.status(500).json({ error: error.message });
  }
});

// ========== FOURNISSEURS ==========
app.get('/api/fournisseurs', async (req, res) => {
  try {
    console.log('📥 GET /api/fournisseurs');
    const googleSheets = await getSheetsClient();
    
    const response = await googleSheets.spreadsheets.values.get({
      spreadsheetId,
      range: 'FOURNISSEURS!A2:E',
    });
    
    const rows = response.data.values || [];
    const fournisseurs = rows.map((row) => ({
      id: row[0] || '',
      nom: row[1] || '',
      totalBons: parseFloat(String(row[2] || '0').replace(/\s/g, '').replace(',', '.')) || 0,
      totalVerse: parseFloat(String(row[3] || '0').replace(/\s/g, '').replace(',', '.')) || 0,
      totalReste: parseFloat(String(row[4] || '0').replace(/\s/g, '').replace(',', '.')) || 0
    })).filter(f => f.nom);
    
    console.log(`✅ ${fournisseurs.length} fournisseurs récupérés`);
    res.json(fournisseurs);
  } catch (error) {
    console.error('❌ Erreur GET fournisseurs:', error.message);
    res.status(500).json({ error: error.message });
  }
});

app.post('/api/fournisseurs', async (req, res) => {
  try {
    console.log('📤 POST /api/fournisseurs', req.body);
    const { nom } = req.body;
    
    if (!nom || nom.trim() === '') {
      console.log('❌ Nom manquant');
      return res.status(400).json({ error: 'Le nom est requis' });
    }
    
    const googleSheets = await getSheetsClient();
    
    const response = await googleSheets.spreadsheets.values.get({
      spreadsheetId,
      range: 'FOURNISSEURS!A2:A',
    });
    
    const rows = response.data.values || [];
    const lastId = rows.length > 0 ? rows[rows.length - 1][0] : 'FOUR000';
    const numericPart = parseInt(lastId.replace('FOUR', '')) || 0;
    const newId = `FOUR${String(numericPart + 1).padStart(3, '0')}`;
    
    await googleSheets.spreadsheets.values.append({
      spreadsheetId,
      range: 'FOURNISSEURS!A2:E',
      valueInputOption: 'USER_ENTERED',
      resource: { values: [[newId, nom.trim(), 0, 0, 0]] },
    });
    
    console.log(`✅ Fournisseur ajouté: ${newId} - ${nom}`);
    res.json({
      id: newId,
      nom: nom.trim(),
      totalBons: 0,
      totalVerse: 0,
      totalReste: 0
    });
  } catch (error) {
    console.error('❌ Erreur POST fournisseurs:', error.message);
    res.status(500).json({ error: error.message });
  }
});

// ========== PAIEMENTS ==========
app.post('/api/paiements', async (req, res) => {
  try {
    console.log('📤 POST /api/paiements', req.body);
    const { fournisseurId, montant, date, description } = req.body;
    
    if (!fournisseurId || !montant || !date) {
      console.log('❌ Données manquantes');
      return res.status(400).json({
        error: 'Fournisseur, montant et date sont requis'
      });
    }
    
    const googleSheets = await getSheetsClient();
    
    // Récupérer le nom du fournisseur
    const fournisseursResponse = await googleSheets.spreadsheets.values.get({
      spreadsheetId,
      range: 'FOURNISSEURS!A2:E',
    });
    
    const fournisseursRows = fournisseursResponse.data.values || [];
    const fournisseur = fournisseursRows.find(row => row[0] === fournisseurId);
    const fournisseurNom = fournisseur ? fournisseur[1] : fournisseurId;
    
    try {
      await googleSheets.spreadsheets.values.get({
        spreadsheetId,
        range: 'PAYEMENT!A1:D1',
      });
    } catch (err) {
      console.log('⚠️ Création de PAYEMENT');
      await googleSheets.spreadsheets.values.update({
        spreadsheetId,
        range: 'PAYEMENT!A1:D1',
        valueInputOption: 'USER_ENTERED',
        resource: { values: [['Date', 'Fournisseur', 'Montant', 'Description']] },
      });
    }
    
    await googleSheets.spreadsheets.values.append({
      spreadsheetId,
      range: 'PAYEMENT!A2:D',
      valueInputOption: 'USER_ENTERED',
      resource: {
        values: [[
          date,
          fournisseurNom,
          parseFloat(montant),
          description || ''
        ]]
      },
    });
    
    console.log(`✅ Paiement ajouté: ${montant} DA pour ${fournisseurNom}`);
    
    await updateFournisseurTotal(fournisseurId);
    
    res.json({
      success: true,
      message: 'Paiement ajouté avec succès',
      data: {
        date,
        fournisseurId,
        fournisseurNom,
        montant: parseFloat(montant),
        description
      }
    });
  } catch (error) {
    console.error('❌ Erreur POST paiements:', error.message);
    res.status(500).json({ error: error.message });
  }
});

app.get('/api/paiements', async (req, res) => {
  try {
    console.log('📥 GET /api/paiements');
    const googleSheets = await getSheetsClient();
    
    const response = await googleSheets.spreadsheets.values.get({
      spreadsheetId,
      range: 'PAYEMENT!A2:D',
    });
    
    const rows = response.data.values || [];
    const paiements = rows.map((row) => ({
      date: row[0] || '',
      fournisseurNom: row[1] || '',
      montant: parseFloat(String(row[2] || '0').replace(/\s/g, '').replace(',', '.')) || 0,
      description: row[3] || ''
    })).filter(p => p.fournisseurNom);
    
    console.log(`✅ ${paiements.length} paiements récupérés`);
    res.json(paiements);
  } catch (error) {
    console.error('❌ Erreur GET paiements:', error.message);
    res.status(500).json({ error: error.message });
  }
});

// ========== BONS ==========
app.get('/api/bons', async (req, res) => {
  try {
    console.log('📥 GET /api/bons');
    const googleSheets = await getSheetsClient();
    
    const response = await googleSheets.spreadsheets.values.get({
      spreadsheetId,
      range: 'BONS!A2:H',
    });
    
    const rows = response.data.values || [];
    const bons = rows.map((row) => ({
      bonNumber: row[0] || '',
      purchaseType: row[1] || '',
      date: row[2] || '',
      bonValue: parseFloat(String(row[3] || '0').replace(/\s/g, '').replace(',', '.')) || 0,
      versement: parseFloat(String(row[4] || '0').replace(/\s/g, '').replace(',', '.')) || 0,
      reste: parseFloat(String(row[5] || '0').replace(/\s/g, '').replace(',', '.')) || 0,
      description: row[6] || '',
      fournisseurId: row[7] || ''
    })).filter(bon => bon.bonNumber);
    
    console.log(`✅ ${bons.length} bons récupérés`);
    res.json(bons);
  } catch (error) {
    console.error('❌ Erreur GET bons:', error.message);
    res.status(500).json({ error: error.message });
  }
});

app.post('/api/bons', async (req, res) => {
  try {
    console.log('📤 POST /api/bons', req.body);
    const { bonNumber, purchaseType, date, bonValue, versement, description, fournisseurId } = req.body;
    
    if (!bonNumber || !date || !bonValue || !purchaseType) {
      console.log('❌ Données manquantes');
      return res.status(400).json({
        error: 'Les champs numéro, type, date et valeur du bon sont requis'
      });
    }
    
    const googleSheets = await getSheetsClient();
    
    const existingBons = await googleSheets.spreadsheets.values.get({
      spreadsheetId,
      range: 'BONS!A2:A',
    });
    
    const existingNumbers = existingBons.data.values || [];
    if (existingNumbers.some(row => row[0] === bonNumber)) {
      console.log('❌ Bon déjà existant');
      return res.status(400).json({ error: 'Ce numéro de bon existe déjà' });
    }
    
    const bonVal = parseFloat(bonValue);
    const vers = parseFloat(versement || 0);
    const reste = bonVal - vers;
    
    await googleSheets.spreadsheets.values.append({
      spreadsheetId,
      range: 'BONS!A2:H',
      valueInputOption: 'USER_ENTERED',
      resource: {
        values: [[
          bonNumber,
          purchaseType,
          date,
          bonVal,
          vers,
          reste,
          description || '',
          fournisseurId || ''
        ]]
      },
    });
    
    console.log(`✅ Bon ajouté: ${bonNumber} - ${bonVal} DA`);
    
    await updateTypeTotal(purchaseType);
    if (fournisseurId) {
      await updateFournisseurTotal(fournisseurId);
    }
    
    res.json({
      success: true,
      message: 'Bon ajouté avec succès',
      data: {
        bonNumber,
        purchaseType,
        date,
        bonValue: bonVal,
        versement: vers,
        reste,
        description,
        fournisseurId
      }
    });
  } catch (error) {
    console.error('❌ Erreur POST bons:', error.message);
    res.status(500).json({ error: error.message });
  }
});

app.get('/api/bons/total', async (req, res) => {
  try {
    console.log('📥 GET /api/bons/total');
    const googleSheets = await getSheetsClient();
    
    const response = await googleSheets.spreadsheets.values.get({
      spreadsheetId,
      range: 'BONS!A2:H',
    });
    
    const rows = response.data.values || [];
    let totalBons = 0, totalVerse = 0, totalReste = 0;
    
    rows.forEach(row => {
      if (row[3]) {
        totalBons += parseFloat(String(row[3]).replace(/\s/g, '').replace(',', '.')) || 0;
        totalVerse += parseFloat(String(row[4] || '0').replace(/\s/g, '').replace(',', '.')) || 0;
        totalReste += parseFloat(String(row[5] || '0').replace(/\s/g, '').replace(',', '.')) || 0;
      }
    });
    
    console.log(`✅ Total calculé: ${totalBons} DA`);
    res.json({ totalBons, totalVerse, totalReste });
  } catch (error) {
    console.error('❌ Erreur GET bons/total:', error.message);
    res.status(500).json({ error: error.message });
  }
});

// ========== EMPLOYEES ==========
app.get('/api/employees', async (req, res) => {
  try {
    console.log('📥 GET /api/employees');
    const googleSheets = await getSheetsClient();
    
    const response = await googleSheets.spreadsheets.values.get({
      spreadsheetId,
      range: 'EMPLOYES!A2:E',
    });
    
    const rows = response.data.values || [];
    const employees = rows.map((row, index) => ({
      id: row[0] || `EMP${String(index + 1).padStart(3, '0')}`,
      name: row[1] || '',
      total: parseFloat(row[2] ? String(row[2]).replace(/\s/g, '').replace(',', '.') : '0') || 0,
      type: row[3] || '',
      netAPayer: parseFloat(row[4] ? String(row[4]).replace(/\s/g, '').replace(',', '.') : '0') || 0
    })).filter(emp => emp.name);
    
    console.log(`✅ ${employees.length} employés récupérés`);
    res.json(employees);
  } catch (error) {
    console.error('❌ Erreur GET employees:', error.message);
    res.status(500).json({ error: error.message });
  }
});

app.post('/api/employees', async (req, res) => {
  try {
    console.log('📤 POST /api/employees', req.body);
    const { name, type } = req.body;
    
    if (!name || name.trim() === '') {
      console.log('❌ Nom manquant');
      return res.status(400).json({ error: 'Le nom est requis' });
    }
    
    if (!type) {
      console.log('❌ Type manquant');
      return res.status(400).json({ error: 'Le type est requis' });
    }
    
    const googleSheets = await getSheetsClient();
    
    const response = await googleSheets.spreadsheets.values.get({
      spreadsheetId,
      range: 'EMPLOYES!A2:A',
    });
    
    const rows = response.data.values || [];
    const lastId = rows.length > 0 ? rows[rows.length - 1][0] : 'EMP000';
    const numericPart = parseInt(lastId.replace('EMP', '')) || 0;
    const newId = `EMP${String(numericPart + 1).padStart(3, '0')}`;
    
    await googleSheets.spreadsheets.values.append({
      spreadsheetId,
      range: 'EMPLOYES!A2:E',
      valueInputOption: 'USER_ENTERED',
      resource: { values: [[newId, name.trim(), 0, type, 0]] },
    });
    
    console.log(`✅ Employé ajouté: ${newId} - ${name} - ${type}`);
    
    // Mettre à jour le total du type
    await updateTypeTotal(type);
    
    res.json({ id: newId, name: name.trim(), total: 0, type: type, netAPayer: 0 });
  } catch (error) {
    console.error('❌ Erreur POST employees:', error.message);
    res.status(500).json({ error: error.message });
  }
});

// ========== NET À PAYER (NOUVEAU) ==========

// Endpoint pour ajouter au net à payer avec remarque
app.post('/api/employees/:employeeId/net-a-payer', async (req, res) => {
  try {
    const { employeeId } = req.params;
    const { montant, remarque } = req.body;
    console.log(`📤 POST /api/employees/${employeeId}/net-a-payer`, req.body);

    if (!montant) {
      return res.status(400).json({ error: 'Le montant est requis' });
    }

    const googleSheets = await getSheetsClient();

    // Récupérer l'employé
    const employeesResponse = await googleSheets.spreadsheets.values.get({
      spreadsheetId,
      range: 'EMPLOYES!A2:E',
    });
    const employeesRows = employeesResponse.data.values || [];
    
    let rowIndex = -1;
    let currentNetAPayer = 0;
    let employeeType = '';
    let employeeName = '';
    
    employeesRows.forEach((row, index) => {
      if (row[0] === employeeId) {
        rowIndex = index + 2;
        employeeName = row[1] || '';
        currentNetAPayer = parseFloat(String(row[4] || '0').replace(/\s/g, '').replace(',', '.')) || 0;
        employeeType = row[3] || '';
      }
    });

    if (rowIndex === -1) {
      return res.status(404).json({ error: 'Employé non trouvé' });
    }

    // Ajouter le montant au net à payer actuel
    const newNetAPayer = currentNetAPayer + parseFloat(montant);
    
    await googleSheets.spreadsheets.values.update({
      spreadsheetId,
      range: `EMPLOYES!E${rowIndex}`,
      valueInputOption: 'USER_ENTERED',
      resource: {
        values: [[newNetAPayer]]
      },
    });

    // Vérifier si la feuille NET_A_PAYER_HISTORIQUE existe, sinon la créer
    try {
      await googleSheets.spreadsheets.values.get({
        spreadsheetId,
        range: 'NET_A_PAYER_HISTORIQUE!A1:E1',
      });
    } catch (err) {
      console.log('⚠️ Création de NET_A_PAYER_HISTORIQUE');
      await googleSheets.spreadsheets.values.update({
        spreadsheetId,
        range: 'NET_A_PAYER_HISTORIQUE!A1:E1',
        valueInputOption: 'USER_ENTERED',
        resource: {
          values: [['Date', 'ID Employé', 'Nom Employé', 'Montant', 'Remarque']]
        },
      });
    }

    // Ajouter l'entrée dans l'historique
    const currentDate = new Date().toISOString().split('T')[0];
    await googleSheets.spreadsheets.values.append({
      spreadsheetId,
      range: 'NET_A_PAYER_HISTORIQUE!A2:E',
      valueInputOption: 'USER_ENTERED',
      resource: {
        values: [[
          currentDate,
          employeeId,
          employeeName,
          parseFloat(montant),
          remarque || ''
        ]]
      },
    });

    console.log(`✅ Net à payer mis à jour: ${currentNetAPayer} + ${montant} = ${newNetAPayer} DA avec remarque: ${remarque}`);

    // Mettre à jour le total du type
    if (employeeType) {
      await updateTypeTotal(employeeType);
    }

    res.json({
      success: true,
      message: 'Net à payer mis à jour',
      oldNetAPayer: currentNetAPayer,
      addedAmount: parseFloat(montant),
      newNetAPayer,
      remarque: remarque || ''
    });

  } catch (error) {
    console.error('❌ Erreur POST net-a-payer:', error.message);
    res.status(500).json({ error: error.message });
  }
});

// Endpoint pour récupérer l'historique du net à payer d'un employé
app.get('/api/employees/:employeeId/net-a-payer-history', async (req, res) => {
  try {
    const { employeeId } = req.params;
    console.log(`📥 GET /api/employees/${employeeId}/net-a-payer-history`);

    const googleSheets = await getSheetsClient();
    
    try {
      const response = await googleSheets.spreadsheets.values.get({
        spreadsheetId,
        range: 'NET_A_PAYER_HISTORIQUE!A2:E',
      });

      const rows = response.data.values || [];
      const history = rows
        .filter(row => row[1] === employeeId)
        .map(row => ({
          date: row[0] || '',
          montant: parseFloat(String(row[3] || '0').replace(/\s/g, '').replace(',', '.')) || 0,
          remarque: row[4] || ''
        }))
        .sort((a, b) => new Date(b.date) - new Date(a.date));

      console.log(`✅ ${history.length} entrées net à payer trouvées pour ${employeeId}`);
      res.json(history);
    } catch (err) {
      console.log('⚠️ Feuille NET_A_PAYER_HISTORIQUE non trouvée');
      res.json([]);
    }

  } catch (error) {
    console.error('❌ Erreur GET net-a-payer-history:', error.message);
    res.status(500).json({ error: error.message });
  }
});

// ========== ADVANCES ==========
app.get('/api/advances', async (req, res) => {
  try {
    console.log('📥 GET /api/advances');
    const googleSheets = await getSheetsClient();
    
    const response = await googleSheets.spreadsheets.values.get({
      spreadsheetId,
      range: 'AVANCES!A2:D',
    });
    
    const rows = response.data.values || [];
    const advances = rows.map((row) => ({
      date: row[0] || '',
      employeeId: row[1] || '',
      employeeName: row[2] || '',
      amount: parseFloat(String(row[3]).replace(/\s/g, '').replace(',', '.')) || 0
    })).filter(adv => adv.employeeId);
    
    console.log(`✅ ${advances.length} avances récupérées`);
    res.json(advances);
  } catch (error) {
    console.error('❌ Erreur GET advances:', error.message);
    res.status(500).json({ error: error.message });
  }
});

// Endpoint pour récupérer l'historique des avances d'un employé
app.get('/api/employees/:employeeId/advances', async (req, res) => {
  try {
    const { employeeId } = req.params;
    console.log(`📥 GET /api/employees/${employeeId}/advances`);
    
    const googleSheets = await getSheetsClient();
    
    const response = await googleSheets.spreadsheets.values.get({
      spreadsheetId,
      range: 'AVANCES!A2:D',
    });
    
    const rows = response.data.values || [];
    const advances = rows
      .filter(row => row[1] === employeeId)
      .map(row => ({
        date: row[0] || '',
        amount: parseFloat(String(row[3]).replace(/\s/g, '').replace(',', '.')) || 0
      }))
      .sort((a, b) => new Date(b.date) - new Date(a.date));
    
    console.log(`✅ ${advances.length} avances trouvées pour ${employeeId}`);
    res.json(advances);
  } catch (error) {
    console.error('❌ Erreur GET employee advances:', error.message);
    res.status(500).json({ error: error.message });
  }
});

// Endpoint mis à jour pour obtenir le détail complet d'un employé (avec historique)
app.get('/api/employees/:employeeId/total-detail', async (req, res) => {
  try {
    const { employeeId } = req.params;
    console.log(`📥 GET /api/employees/${employeeId}/total-detail`);

    const googleSheets = await getSheetsClient();

    // Récupérer les infos de l'employé
    const employeeResponse = await googleSheets.spreadsheets.values.get({
      spreadsheetId,
      range: 'EMPLOYES!A2:E',
    });
    const employeeRows = employeeResponse.data.values || [];
    const employeeData = employeeRows.find(row => row[0] === employeeId);

    if (!employeeData) {
      return res.status(404).json({ error: 'Employé non trouvé' });
    }

    const employeeType = employeeData[3] || '';
    const netAPayer = parseFloat(String(employeeData[4] || '0').replace(/\s/g, '').replace(',', '.')) || 0;

    // Calculer total des avances
    const totalAvances = await calculateEmployeeAdvancesTotal(employeeId);

    // Calculer total des bons du type
    let totalBonsType = 0;
    if (employeeType) {
      totalBonsType = await calculateTypeBonsTotal(employeeType);
    }

    const totalFinal = totalAvances + totalBonsType;
    const resteAPayer = netAPayer - totalAvances;

    // Récupérer l'historique du net à payer
    let netAPayerHistory = [];
    try {
      const historyResponse = await googleSheets.spreadsheets.values.get({
        spreadsheetId,
        range: 'NET_A_PAYER_HISTORIQUE!A2:E',
      });
      const historyRows = historyResponse.data.values || [];
      netAPayerHistory = historyRows
        .filter(row => row[1] === employeeId)
        .map(row => ({
          date: row[0] || '',
          montant: parseFloat(String(row[3] || '0').replace(/\s/g, '').replace(',', '.')) || 0,
          remarque: row[4] || ''
        }))
        .sort((a, b) => new Date(b.date) - new Date(a.date));
    } catch (err) {
      console.log('⚠️ Historique net à payer non disponible');
    }

    console.log(`✅ Détail employé: Avances=${totalAvances}, Net=${netAPayer}, Reste=${resteAPayer}`);

    res.json({
      totalAvances,
      totalBonsType,
      totalFinal,
      netAPayer,
      resteAPayer,
      type: employeeType,
      netAPayerHistory
    });

  } catch (error) {
    console.error('❌ Erreur GET employee total-detail:', error.message);
    res.status(500).json({ error: error.message });
  }
});

app.post('/api/advances', async (req, res) => {
  try {
    console.log('📤 POST /api/advances', req.body);
    const { employeeId, employeeName, amount, date } = req.body;
    
    if (!employeeId || !amount || !date) {
      console.log('❌ Données manquantes');
      return res.status(400).json({ error: 'Tous les champs sont requis' });
    }
    
    const googleSheets = await getSheetsClient();
    
    await googleSheets.spreadsheets.values.append({
      spreadsheetId,
      range: 'AVANCES!A2:D',
      valueInputOption: 'USER_ENTERED',
      resource: {
        values: [[date, employeeId, employeeName, parseFloat(amount)]]
      },
    });
    
    console.log(`✅ Avance ajoutée: ${amount} DA pour ${employeeId}`);
    
    const newTotal = await updateEmployeeTotal(employeeId);
    
    res.json({
      success: true,
      message: 'Avance ajoutée avec succès',
      data: { date, employeeId, employeeName, amount },
      newTotal
    });
  } catch (error) {
    console.error('❌ Erreur POST advances:', error.message);
    res.status(500).json({ error: error.message });
  }
});

// ========== ENTREES ==========
app.get('/api/entrees', async (req, res) => {
  try {
    console.log('📥 GET /api/entrees');
    const googleSheets = await getSheetsClient();
    
    const response = await googleSheets.spreadsheets.values.get({
      spreadsheetId,
      range: 'ENTREES!A2:C',
    });
    
    const rows = response.data.values || [];
    const entrees = rows.map((row) => ({
      date: row[0] || '',
      montant: parseFloat(String(row[1]).replace(/\s/g, '').replace(',', '.')) || 0,
      remarque: row[2] || ''
    })).filter(entree => entree.date);
    
    console.log(`✅ ${entrees.length} entrées récupérées`);
    res.json(entrees);
  } catch (error) {
    console.error('❌ Erreur GET entrees:', error.message);
    res.status(500).json({ error: error.message });
  }
});

app.post('/api/entrees', async (req, res) => {
  try {
    console.log('📤 POST /api/entrees', req.body);
    const { montant, date, remarque } = req.body;
    
    if (!montant || !date) {
      console.log('❌ Données manquantes');
      return res.status(400).json({
        error: 'Les champs montant et date sont requis'
      });
    }
    
    const googleSheets = await getSheetsClient();
    
    await googleSheets.spreadsheets.values.append({
      spreadsheetId,
      range: 'ENTREES!A2:C',
      valueInputOption: 'USER_ENTERED',
      resource: {
        values: [[date, parseFloat(montant), remarque || '']]
      },
    });
    
    console.log(`✅ Entrée ajoutée: ${montant} DA`);
    
    res.json({
      success: true,
      message: 'Entrée ajoutée avec succès',
      data: {
        date,
        montant: parseFloat(montant),
        remarque: remarque || ''
      }
    });
  } catch (error) {
    console.error('❌ Erreur POST entrees:', error.message);
    res.status(500).json({ error: error.message });
  }
});

app.get('/api/entrees/total', async (req, res) => {
  try {
    console.log('📥 GET /api/entrees/total');
    const googleSheets = await getSheetsClient();
    
    const response = await googleSheets.spreadsheets.values.get({
      spreadsheetId,
      range: 'ENTREES!A2:C',
    });
    
    const rows = response.data.values || [];
    let total = 0;
    
    rows.forEach(row => {
      if (row[1]) {
        const amount = parseFloat(String(row[1]).replace(/\s/g, '').replace(',', '.'));
        if (!isNaN(amount)) total += amount;
      }
    });
    
    console.log(`✅ Total entrées: ${total} DA`);
    res.json({ total });
  } catch (error) {
    console.error('❌ Erreur GET entrees/total:', error.message);
    res.status(500).json({ error: error.message });
  }
});

const PORT = 3000;
app.listen(PORT, () => {
  console.log(`✅ Serveur démarré sur http://localhost:${PORT}`);
});