const express = require('express');
const cors = require('cors');
const { google } = require('googleapis');

const app = express();
app.use(cors());
app.use(express.json());

const spreadsheetId = '1EA3afTH28mJgCQnpKzlz8wWOmmz1kYSr8Cgg4H9EtVg';

// Fonction pour obtenir le client Google Sheets
async function getSheetsClient() {
  const auth = new google.auth.GoogleAuth({
    keyFile: 'credentials.json',
    scopes: ['https://www.googleapis.com/auth/spreadsheets'],
  });
  const client = await auth.getClient();
  return google.sheets({ version: 'v4', auth: client });
}

// Fonction pour mettre à jour le total des avances d'un employé dans Feuille2
async function updateEmployeeTotal(employeeId) {
  try {
    const googleSheets = await getSheetsClient();
    
    // Récupérer toutes les avances de Feuille3 (A=Date, B=ID, C=Nom, D=Montant)
    const advancesResponse = await googleSheets.spreadsheets.values.get({
      spreadsheetId,
      range: 'Feuille3!A2:D', // Commence à la ligne 2 pour ignorer l'en-tête
    });

    const advancesRows = advancesResponse.data.values || [];
    let total = 0;

    // Calculer le total pour cet employé
    advancesRows.forEach(row => {
      // row[0] = Date, row[1] = ID Employé, row[2] = Nom, row[3] = Montant
      if (row[1] === employeeId && row[3]) {
        // Nettoyer le montant : enlever les espaces et remplacer virgule par point
        const cleanAmount = String(row[3]).replace(/\s/g, '').replace(',', '.');
        const amount = parseFloat(cleanAmount);
        if (!isNaN(amount)) {
          total += amount;
        }
      }
    });

    console.log(`Total calculé pour ${employeeId}: ${total}`);

    // Trouver la ligne de l'employé dans Feuille2
    const employeesResponse = await googleSheets.spreadsheets.values.get({
      spreadsheetId,
      range: 'Feuille2!A2:C', // Commence à la ligne 2 pour ignorer l'en-tête
    });

    const employeesRows = employeesResponse.data.values || [];
    let rowIndex = -1;

    employeesRows.forEach((row, index) => {
      if (row[0] === employeeId) {
        rowIndex = index + 2; // +2 car on commence à la ligne 2 (en-tête = ligne 1)
      }
    });

    if (rowIndex !== -1) {
      // Mettre à jour la colonne C (Total) dans Feuille2
      await googleSheets.spreadsheets.values.update({
        spreadsheetId,
        range: `Feuille2!C${rowIndex}`,
        valueInputOption: 'USER_ENTERED',
        resource: {
          values: [[total]],
        },
      });
      console.log(`Total mis à jour dans Feuille2!C${rowIndex}: ${total}`);
    } else {
      console.log(`Employé ${employeeId} non trouvé dans Feuille2`);
    }

    return total;
  } catch (error) {
    console.error('Erreur lors de la mise à jour du total:', error);
    throw error;
  }
}

// ========== ROUTES POUR LES EMPLOYÉS ==========

// GET - Récupérer tous les employés
app.get('/api/employees', async (req, res) => {
  try {
    const googleSheets = await getSheetsClient();
    
    const response = await googleSheets.spreadsheets.values.get({
      spreadsheetId,
      range: 'Feuille2!A2:C', // Commence à la ligne 2 pour ignorer l'en-tête
    });

    const rows = response.data.values || [];
    
    const employees = rows.map((row, index) => {
      const id = row[0] || `EMP${String(index + 1).padStart(3, '0')}`;
      const name = row[1] || '';
      // Nettoyer le total : enlever les espaces et remplacer virgule par point
      const cleanTotal = row[2] ? String(row[2]).replace(/\s/g, '').replace(',', '.') : '0';
      const total = parseFloat(cleanTotal) || 0;
      
      return {
        id,
        name,
        total
      };
    }).filter(emp => emp.name); // Filtrer les lignes vides

    console.log('Employés récupérés:', employees);
    res.json(employees);
  } catch (error) {
    console.error('Erreur lors de la récupération des employés:', error);
    res.status(500).json({ error: 'Erreur serveur' });
  }
});

// POST - Ajouter un nouvel employé
app.post('/api/employees', async (req, res) => {
  try {
    const { name } = req.body;
    
    if (!name) {
      return res.status(400).json({ error: 'Le nom est requis' });
    }

    const googleSheets = await getSheetsClient();
    
    // Récupérer tous les employés existants (sans l'en-tête)
    const response = await googleSheets.spreadsheets.values.get({
      spreadsheetId,
      range: 'Feuille2!A2:A', // Commence à la ligne 2
    });

    const rows = response.data.values || [];
    
    // Trouver le dernier ID
    const lastId = rows.length > 0 ? rows[rows.length - 1][0] : 'EMP000';
    const numericPart = parseInt(lastId.replace('EMP', '')) || 0;
    const newId = `EMP${String(numericPart + 1).padStart(3, '0')}`;

    // Ajouter le nouvel employé avec total initial = 0
    await googleSheets.spreadsheets.values.append({
      spreadsheetId,
      range: 'Feuille2!A2:C', // Ajoute après la ligne d'en-tête
      valueInputOption: 'USER_ENTERED',
      resource: {
        values: [[newId, name, 0]],
      },
    });

    console.log(`Nouvel employé ajouté: ${newId} - ${name}`);
    res.json({ id: newId, name, total: 0 });
  } catch (error) {
    console.error('Erreur lors de l\'ajout de l\'employé:', error);
    res.status(500).json({ error: 'Erreur serveur' });
  }
});

// GET - Récupérer le total des avances par employé
app.get('/api/employees/:id/total', async (req, res) => {
  try {
    const { id } = req.params;
    const googleSheets = await getSheetsClient();
    
    const response = await googleSheets.spreadsheets.values.get({
      spreadsheetId,
      range: 'Feuille2!A2:C', // Commence à la ligne 2 pour ignorer l'en-tête
    });

    const rows = response.data.values || [];
    let total = 0;

    rows.forEach(row => {
      if (row[0] === id && row[2]) {
        const cleanTotal = String(row[2]).replace(/\s/g, '').replace(',', '.');
        total = parseFloat(cleanTotal) || 0;
      }
    });

    res.json({ employeeId: id, total });
  } catch (error) {
    console.error('Erreur lors du calcul du total:', error);
    res.status(500).json({ error: 'Erreur serveur' });
  }
});

// GET - Récupérer l'historique des avances d'un employé
app.get('/api/employees/:id/advances', async (req, res) => {
  try {
    const { id } = req.params;
    const googleSheets = await getSheetsClient();
    
    const response = await googleSheets.spreadsheets.values.get({
      spreadsheetId,
      range: 'Feuille3!A2:D',
    });

    const rows = response.data.values || [];
    
    // Filtrer les avances pour cet employé
    const advances = rows
      .filter(row => row[1] === id)
      .map((row) => ({
        date: row[0] || '',
        employeeId: row[1] || '',
        employeeName: row[2] || '',
        amount: parseFloat(String(row[3]).replace(/\s/g, '').replace(',', '.')) || 0
      }))
      .sort((a, b) => new Date(b.date) - new Date(a.date)); // Trier par date décroissante

    console.log(`Historique récupéré pour ${id}:`, advances);
    res.json(advances);
  } catch (error) {
    console.error('Erreur lors de la récupération de l\'historique:', error);
    res.status(500).json({ error: 'Erreur serveur' });
  }
});

// ========== ROUTES POUR LES AVANCES ==========

// GET - Récupérer toutes les avances
app.get('/api/advances', async (req, res) => {
  try {
    const googleSheets = await getSheetsClient();
    
    const response = await googleSheets.spreadsheets.values.get({
      spreadsheetId,
      range: 'Feuille3!A2:D', // Commence à la ligne 2 pour ignorer l'en-tête
    });

    const rows = response.data.values || [];
    
    const advances = rows.map((row) => ({
      date: row[0] || '',
      employeeId: row[1] || '',
      employeeName: row[2] || '',
      amount: parseFloat(String(row[3]).replace(/\s/g, '').replace(',', '.')) || 0
    })).filter(adv => adv.employeeId); // Filtrer les lignes vides

    res.json(advances);
  } catch (error) {
    console.error('Erreur lors de la récupération des avances:', error);
    res.status(500).json({ error: 'Erreur serveur' });
  }
});

// POST - Ajouter une nouvelle avance
app.post('/api/advances', async (req, res) => {
  try {
    const { employeeId, employeeName, amount, date } = req.body;
    
    if (!employeeId || !amount || !date) {
      return res.status(400).json({ error: 'Tous les champs sont requis' });
    }

    const googleSheets = await getSheetsClient();

    // Ajouter la nouvelle avance dans Feuille3
    await googleSheets.spreadsheets.values.append({
      spreadsheetId,
      range: 'Feuille3!A2:D', // Ajoute après la ligne d'en-tête
      valueInputOption: 'USER_ENTERED',
      resource: {
        values: [[date, employeeId, employeeName, parseFloat(amount)]],
      },
    });

    console.log(`Avance ajoutée: ${date} - ${employeeId} - ${amount}€`);

    // Mettre à jour le total dans Feuille2 colonne C
    const newTotal = await updateEmployeeTotal(employeeId);

    res.json({ 
      success: true, 
      message: 'Avance ajoutée avec succès',
      data: { date, employeeId, employeeName, amount },
      newTotal
    });
  } catch (error) {
    console.error('Erreur lors de l\'ajout de l\'avance:', error);
    res.status(500).json({ error: 'Erreur serveur' });
  }
});

// ========== ROUTES POUR LES ENTRÉES (REVENUS) ==========

// GET - Récupérer toutes les entrées
app.get('/api/entrees', async (req, res) => {
  try {
    const googleSheets = await getSheetsClient();
    
    const response = await googleSheets.spreadsheets.values.get({
      spreadsheetId,
      range: 'Feuille4!A2:C', // Date, Montant, Remarque (ignorer l'en-tête)
    });

    const rows = response.data.values || [];
    
    const entrees = rows.map((row) => ({
      date: row[0] || '',
      montant: parseFloat(String(row[1]).replace(/\s/g, '').replace(',', '.')) || 0,
      remarque: row[2] || ''
    })).filter(entree => entree.date); // Filtrer les lignes vides

    console.log('Entrées récupérées:', entrees);
    res.json(entrees);
  } catch (error) {
    console.error('Erreur lors de la récupération des entrées:', error);
    res.status(500).json({ error: 'Erreur serveur' });
  }
});

// POST - Ajouter une nouvelle entrée
app.post('/api/entrees', async (req, res) => {
  try {
    const { montant, date, remarque } = req.body;
    
    if (!montant || !date) {
      return res.status(400).json({ error: 'Les champs montant et date sont requis' });
    }

    const googleSheets = await getSheetsClient();

    // Ajouter la nouvelle entrée dans Feuille4
    await googleSheets.spreadsheets.values.append({
      spreadsheetId,
      range: 'Feuille4!A2:C', // Ajoute après la ligne d'en-tête
      valueInputOption: 'USER_ENTERED',
      resource: {
        values: [[date, parseFloat(montant), remarque || '']],
      },
    });

    console.log(`Entrée ajoutée: ${date} - ${montant}€ - ${remarque || 'Pas de remarque'}`);

    res.json({ 
      success: true, 
      message: 'Entrée ajoutée avec succès',
      data: { date, montant: parseFloat(montant), remarque: remarque || '' }
    });
  } catch (error) {
    console.error('Erreur lors de l\'ajout de l\'entrée:', error);
    res.status(500).json({ error: 'Erreur serveur' });
  }
});

// GET - Récupérer le total des entrées
app.get('/api/entrees/total', async (req, res) => {
  try {
    const googleSheets = await getSheetsClient();
    
    const response = await googleSheets.spreadsheets.values.get({
      spreadsheetId,
      range: 'Feuille4!A2:C', // Date, Montant, Remarque
    });

    const rows = response.data.values || [];
    let total = 0;

    rows.forEach(row => {
      if (row[1]) {
        const cleanAmount = String(row[1]).replace(/\s/g, '').replace(',', '.');
        const amount = parseFloat(cleanAmount);
        if (!isNaN(amount)) {
          total += amount;
        }
      }
    });

    console.log(`Total des entrées: ${total}`);
    res.json({ total });
  } catch (error) {
    console.error('Erreur lors du calcul du total des entrées:', error);
    res.status(500).json({ error: 'Erreur serveur' });
  }
});

// ========== ROUTES POUR LES BONS D'ACHAT ==========

// GET - Récupérer tous les bons
app.get('/api/bons', async (req, res) => {
  try {
    const googleSheets = await getSheetsClient();
    
    const response = await googleSheets.spreadsheets.values.get({
      spreadsheetId,
      range: 'Feuille5!A2:E', // Numéro, Type, Date, Montant, Description
    });

    const rows = response.data.values || [];
    
    const bons = rows.map((row) => ({
      bonNumber: row[0] || '',
      purchaseType: row[1] || '',
      date: row[2] || '',
      amount: parseFloat(String(row[3]).replace(/\s/g, '').replace(',', '.')) || 0,
      description: row[4] || ''
    })).filter(bon => bon.bonNumber); // Filtrer les lignes vides

    console.log('Bons récupérés:', bons);
    res.json(bons);
  } catch (error) {
    console.error('Erreur lors de la récupération des bons:', error);
    res.status(500).json({ error: 'Erreur serveur' });
  }
});

// POST - Ajouter un nouveau bon
app.post('/api/bons', async (req, res) => {
  try {
    const { bonNumber, purchaseType, date, amount, description } = req.body;
    
    if (!bonNumber || !date || !amount) {
      return res.status(400).json({ error: 'Les champs numéro, date et montant sont requis' });
    }

    const googleSheets = await getSheetsClient();

    // Vérifier si le numéro de bon existe déjà
    const existingBons = await googleSheets.spreadsheets.values.get({
      spreadsheetId,
      range: 'Feuille5!A2:A',
    });

    const existingNumbers = existingBons.data.values || [];
    const bonExists = existingNumbers.some(row => row[0] === bonNumber);

    if (bonExists) {
      return res.status(400).json({ error: 'Ce numéro de bon existe déjà' });
    }

    // Ajouter le nouveau bon dans Feuille5
    await googleSheets.spreadsheets.values.append({
      spreadsheetId,
      range: 'Feuille5!A2:E',
      valueInputOption: 'USER_ENTERED',
      resource: {
        values: [[bonNumber, purchaseType || 'transport', date, parseFloat(amount), description || '']],
      },
    });

    console.log(`Bon ajouté: ${bonNumber} - ${amount}€`);

    res.json({ 
      success: true, 
      message: 'Bon ajouté avec succès',
      data: { bonNumber, purchaseType, date, amount: parseFloat(amount), description }
    });
  } catch (error) {
    console.error('Erreur lors de l\'ajout du bon:', error);
    res.status(500).json({ error: 'Erreur serveur' });
  }
});

// GET - Récupérer le total des bons
app.get('/api/bons/total', async (req, res) => {
  try {
    const googleSheets = await getSheetsClient();
    
    const response = await googleSheets.spreadsheets.values.get({
      spreadsheetId,
      range: 'Feuille5!A2:E',
    });

    const rows = response.data.values || [];
    let total = 0;

    rows.forEach(row => {
      if (row[3]) {
        const cleanAmount = String(row[3]).replace(/\s/g, '').replace(',', '.');
        const amount = parseFloat(cleanAmount);
        if (!isNaN(amount)) {
          total += amount;
        }
      }
    });

    console.log(`Total des bons: ${total}`);
    res.json({ total });
  } catch (error) {
    console.error('Erreur lors du calcul du total des bons:', error);
    res.status(500).json({ error: 'Erreur serveur' });
  }
});

// GET - Récupérer les bons par type
app.get('/api/bons/type/:type', async (req, res) => {
  try {
    const { type } = req.params;
    const googleSheets = await getSheetsClient();
    
    const response = await googleSheets.spreadsheets.values.get({
      spreadsheetId,
      range: 'Feuille5!A2:E',
    });

    const rows = response.data.values || [];
    
    const bons = rows
      .map((row) => ({
        bonNumber: row[0] || '',
        purchaseType: row[1] || '',
        date: row[2] || '',
        amount: parseFloat(String(row[3]).replace(/\s/g, '').replace(',', '.')) || 0,
        description: row[4] || ''
      }))
      .filter(bon => bon.purchaseType === type);

    res.json(bons);
  } catch (error) {
    console.error('Erreur lors de la récupération des bons par type:', error);
    res.status(500).json({ error: 'Erreur serveur' });
  }
});

// Démarrage du serveur
app.listen(3000, () => {
  console.log('Serveur démarré sur http://localhost:3000');
});