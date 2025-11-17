/**
 * @fileoverview Backend script for the interactive learning platform.
 * Manages user authentication and progress storage in a Google Sheet.
 */

// --- CONFIGURATION ---
const SPREADSHEET_ID = "VOTRE_ID_DE_FEUILLE_DE_CALCUL_ICI"; // ⚠️ REMPLACEZ CECI
const USERS_SHEET_NAME = "Utilisateurs";
const PROGRESS_SHEET_NAME = "Progression";

/**
 * [SETUP] Exécutez cette fonction manuellement une fois depuis l'éditeur Apps Script.
 * Elle préparera la feuille de calcul en créant les feuilles et les en-têtes nécessaires.
 */
function setup() {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const ui = SpreadsheetApp.getUi();

    // Initialisation de la feuille "Utilisateurs"
    let usersSheet = ss.getSheetByName(USERS_SHEET_NAME);
    if (!usersSheet) {
        usersSheet = ss.insertSheet(USERS_SHEET_NAME);
    }
    if (usersSheet.getRange(1, 1).getValue() === '') {
        usersSheet.getRange(1, 1, 1, 2).setValues([['username', 'password']]);
        usersSheet.setFrozenRows(1);
        ui.alert(`Feuille "${USERS_SHEET_NAME}" initialisée.`);
    }

    // Initialisation de la feuille "Progression"
    let progressSheet = ss.getSheetByName(PROGRESS_SHEET_NAME);
    if (!progressSheet) {
        progressSheet = ss.insertSheet(PROGRESS_SHEET_NAME);
    }
    if (progressSheet.getRange(1, 1).getValue() === '') {
        const headers = ['userId', 'courseId', 'lessonId', 'code', 'completed', 'lastUpdated'];
        progressSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
        progressSheet.setFrozenRows(1);
        ui.alert(`Feuille "${PROGRESS_SHEET_NAME}" initialisée.`);
    }

    ui.alert('Configuration terminée !');
}

/**
 * Gère les requêtes GET pour récupérer la progression d'un utilisateur.
 */
function doGet(e) {
    // Pour l'instant, doGet n'est utilisé que pour la progression.
    const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(PROGRESS_SHEET_NAME);
    const userId = e.parameter.userId;

    if (!userId) {
        return createJsonResponse({ status: "error", message: "userId manquant" });
    }

    const data = sheet.getDataRange().getValues();
    const userProgress = [];
    const header = data[0];
    const userIdCol = header.indexOf('userId');
    const lessonIdCol = header.indexOf('lessonId');
    const codeCol = header.indexOf('code');
    const completedCol = header.indexOf('completed');

    for (let i = 1; i < data.length; i++) {
        if (data[i][userIdCol] === userId) {
            userProgress.push({
                lessonId: data[i][lessonIdCol],
                code: data[i][codeCol],
                completed: data[i][completedCol],
            });
        }
    }

    return createJsonResponse({ status: "success", data: userProgress });
}

/**
 * Gère les requêtes POST pour l'inscription, la connexion et la sauvegarde de la progression.
 */
function doPost(e) {
    const params = e.parameter;
    const action = params.action;

    if (action === 'register') {
        return handleRegister(params);
    }
    if (action === 'login') {
        return handleLogin(params);
    }

    // Si pas d'action, on suppose une mise à jour de la progression
    try {
        const progressData = JSON.parse(e.postData.contents);
        return handleProgressUpdate(progressData);
    } catch (err) {
        return createJsonResponse({ status: "error", message: "Données de progression invalides." });
    }
}

function handleRegister(params) {
    const { username, password } = params;
    if (!username || !password) {
        return createJsonResponse({ status: "error", message: "Nom d'utilisateur ou mot de passe manquant." });
    }

    const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(USERS_SHEET_NAME);
    const data = sheet.getDataRange().getValues();

    for (let i = 1; i < data.length; i++) {
        if (data[i][0] === username) {
            return createJsonResponse({ status: "error", message: "Ce nom d'utilisateur existe déjà." });
        }
    }

    // ⚠️ AVERTISSEMENT DE SÉCURITÉ : Ne jamais stocker de mots de passe en clair dans une application réelle !
    // Utilisez un hachage sécurisé (ex: bcrypt). Ceci est une simplification pour ce projet.
    sheet.appendRow([username, password]);
    return createJsonResponse({ status: "success", message: "Inscription réussie." });
}

function handleLogin(params) {
    const { username, password } = params;
    if (!username || !password) {
        return createJsonResponse({ status: "error", message: "Nom d'utilisateur ou mot de passe manquant." });
    }

    const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(USERS_SHEET_NAME);
    const data = sheet.getDataRange().getValues();

    for (let i = 1; i < data.length; i++) {
        if (data[i][0] === username && data[i][1] === password) {
            return createJsonResponse({ status: "success", message: "Connexion réussie." });
        }
    }

    return createJsonResponse({ status: "error", message: "Nom d'utilisateur ou mot de passe incorrect." });
}

function handleProgressUpdate(body) {
    const { userId, courseId, lessonId, code, completed } = body;
    if (!userId || !courseId || !lessonId) {
        return createJsonResponse({ status: "error", message: "Données de progression manquantes." });
    }

    const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(PROGRESS_SHEET_NAME);
    const data = sheet.getDataRange().getValues();
    let rowIndex = -1;

    for (let i = 1; i < data.length; i++) {
        if (data[i][0] === userId && data[i][1] === courseId && data[i][2] === lessonId) {
            rowIndex = i + 1;
            break;
        }
    }

    const rowData = [userId, courseId, lessonId, code, completed, new Date()];

    if (rowIndex !== -1) {
        sheet.getRange(rowIndex, 1, 1, rowData.length).setValues([rowData]);
    } else {
        sheet.appendRow(rowData);
    }

    return createJsonResponse({ status: "success", message: "Progression sauvegardée." });
}

/**
 * Crée une réponse JSON standard.
 */
function createJsonResponse(obj) {
    return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
