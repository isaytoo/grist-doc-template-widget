/**
 * Grist Document Template (Mail Merge) Widget
 * WYSIWYG editor with Grist field variables, mail merge preview,
 * Word import, and PDF generation.
 *
 * @author Said Hamadou
 * @license Apache-2.0
 * @copyright 2026 Said Hamadou
 */

// =============================================================================
// i18n
// =============================================================================

var currentLang = 'fr';
var columnMetadata = {}; // Store column metadata (type, reference info)
var referenceTables = {}; // Cache for referenced table data
var referenceDisplayValues = {}; // Map ref table -> id -> display value (e.g., PARAMETRES -> 60 -> "DUMZ 60")
var columnIdToName = {}; // Map column ID -> column name (for resolving visibleCol)

var i18n = {
  fr: {
    title: 'Document Template',
    notInGrist: 'Ce widget doit être utilisé dans Grist.',
    tabEditor: 'Éditeur',
    tabPreview: 'Prévisualisation',
    tabPdf: 'Générer PDF',
    selectTable: '📊 Table source :',
    selectTableOption: '-- Choisir une table --',
    importTitle: 'Importer un document Word',
    importDrop: 'Glissez un fichier .docx ici ou cliquez pour parcourir',
    importSuccess: 'Document Word importé avec succès !',
    importError: 'Erreur lors de l\'import : ',
    varTitle: 'Variables disponibles',
    varHint: '(cliquez pour insérer)',
    saveTemplate: 'Sauvegarder le modèle',
    clearEditor: 'Vider l\'éditeur',
    templateSaved: 'Modèle sauvegardé !',
    templateCleared: 'Éditeur vidé.',
    templateLoaded: 'Modèle chargé depuis la sauvegarde.',
    recordLabel: 'Enregistrement',
    previewEmpty: 'Sélectionnez une table et créez un modèle pour voir la prévisualisation.',
    pdfSingle: 'PDF de cet enregistrement',
    pdfTitle: 'Générer les PDF',
    pdfDesc: 'Générez un PDF pour chaque enregistrement de la table, ou un PDF combiné.',
    pdfFilename: 'Nom du fichier :',
    pdfMode: 'Mode :',
    pdfModeAll: 'Tous les enregistrements (1 PDF)',
    pdfModeCurrent: 'Enregistrement actuel uniquement',
    pdfPageSize: 'Format :',
    pdfGenerate: 'Générer le PDF',
    pdfGenerating: 'Génération en cours... {current}/{total}',
    pdfDone: 'PDF généré avec succès ! ({count} pages)',
    pdfError: 'Erreur lors de la génération : ',
    footerCreated: 'Créé par',
    confirmClear: 'Voulez-vous vraiment vider l\'éditeur ?',
    confirmClearTitle: 'Vider l\'éditeur',
    cancel: 'Annuler',
    confirm: 'Confirmer',
    pdfCancel: 'Annuler (conserver le partiel)',
    pdfCancelled: 'Génération annulée. PDF partiel sauvegardé ({count} pages).',
    noTemplate: 'Aucun modèle. Créez d\'abord un document dans l\'onglet Éditeur.',
    noData: 'Aucune donnée dans la table sélectionnée.',
    editorPlaceholder: '<p style="color:#94a3b8;">Commencez à écrire votre document ici... Utilisez les variables ci-dessus pour insérer des champs dynamiques.</p>',
    templateName: 'Nom du modèle :',
    templateNamePlaceholder: 'Ex: Courrier standard, PV réunion...',
    templateSelect: 'Modèles enregistrés :',
    templateSelectDefault: '-- Nouveau modèle --',
    templateDeleteConfirm: 'Supprimer le modèle "{name}" ?',
    templateDeleted: 'Modèle "{name}" supprimé.',
    templateDelete: 'Supprimer',
    templateLoad: 'Charger',
    loopHint: 'Boucle (plusieurs lignes)',
    loopSyntax: '{{#each Colonne=Valeur}}...{{/each}}',
    loopExample: 'Ex: {{#each Date=16/02/26}}{{Prenom}}<br>{{/each}}',
    tableLoopBtn: 'Tableau avec boucle',
    tableLoopHint: 'Insérer un tableau qui répète les lignes filtrées',
    tableLoopInserted: 'Tableau avec boucle inséré',
    importBtn: 'Importer .docx',
    boolFormat: 'Cases à cocher :',
    boolFormatText: 'Oui / Non',
    boolFormatCheckbox: '☑ / ☐',
    skipEmptyPages: 'Pages vides :',
    skipEmptyPagesYes: 'Ignorer (recto seul)',
    skipEmptyPagesNo: 'Conserver (recto-verso)'
  },
  en: {
    title: 'Document Template',
    notInGrist: 'This widget must be used inside Grist.',
    tabEditor: 'Editor',
    tabPreview: 'Preview',
    tabPdf: 'Generate PDF',
    selectTable: '📊 Source table:',
    selectTableOption: '-- Choose a table --',
    importTitle: 'Import a Word document',
    importDrop: 'Drag a .docx file here or click to browse',
    importSuccess: 'Word document imported successfully!',
    importError: 'Error importing: ',
    varTitle: 'Available variables',
    varHint: '(click to insert)',
    saveTemplate: 'Save template',
    clearEditor: 'Clear editor',
    templateSaved: 'Template saved!',
    templateCleared: 'Editor cleared.',
    templateLoaded: 'Template loaded from saved data.',
    recordLabel: 'Record',
    previewEmpty: 'Select a table and create a template to see the preview.',
    pdfSingle: 'PDF of this record',
    pdfTitle: 'Generate PDFs',
    pdfDesc: 'Generate a PDF for each record in the table, or a combined PDF.',
    pdfFilename: 'File name:',
    pdfMode: 'Mode:',
    pdfModeAll: 'All records (1 PDF)',
    pdfModeCurrent: 'Current record only',
    pdfPageSize: 'Page size:',
    boolFormat: 'Checkboxes:',
    boolFormatText: 'Yes / No',
    boolFormatCheckbox: '☑ / ☐',
    skipEmptyPages: 'Empty pages:',
    skipEmptyPagesYes: 'Skip (single-sided)',
    skipEmptyPagesNo: 'Keep (double-sided)',
    pdfGenerate: 'Generate PDF',
    pdfGenerating: 'Generating... {current}/{total}',
    pdfDone: 'PDF generated successfully! ({count} pages)',
    pdfError: 'Error generating: ',
    footerCreated: 'Created by',
    confirmClear: 'Do you really want to clear the editor?',
    confirmClearTitle: 'Clear editor',
    cancel: 'Cancel',
    confirm: 'Confirm',
    pdfCancel: 'Cancel (keep partial)',
    pdfCancelled: 'Generation cancelled. Partial PDF saved ({count} pages).',
    noTemplate: 'No template. Create a document in the Editor tab first.',
    noData: 'No data in the selected table.',
    editorPlaceholder: '<p style="color:#94a3b8;">Start writing your document here... Use the variables above to insert dynamic fields.</p>',
    templateName: 'Template name:',
    templateNamePlaceholder: 'E.g.: Standard letter, Meeting notes...',
    templateSelect: 'Saved templates:',
    templateSelectDefault: '-- New template --',
    templateDeleteConfirm: 'Delete template "{name}"?',
    templateDeleted: 'Template "{name}" deleted.',
    templateDelete: 'Delete',
    templateLoad: 'Load',
    loopHint: 'Loop (multiple rows)',
    loopSyntax: '{{#each Column=Value}}...{{/each}}',
    loopExample: 'Ex: {{#each Date=16/02/26}}{{FirstName}}<br>{{/each}}',
    tableLoopBtn: 'Table with loop',
    tableLoopHint: 'Insert a table that repeats filtered rows',
    tableLoopInserted: 'Table with loop inserted',
    importBtn: 'Import .docx'
  }
};

function t(key) {
  return (i18n[currentLang] && i18n[currentLang][key]) || (i18n.fr[key]) || key;
}

function setLang(lang) {
  currentLang = lang;
  document.querySelectorAll('.lang-btn').forEach(function(btn) {
    btn.classList.toggle('active', btn.textContent.trim() === lang.toUpperCase());
  });
  document.querySelectorAll('[data-i18n]').forEach(function(el) {
    var key = el.getAttribute('data-i18n');
    if (i18n[lang][key]) el.textContent = i18n[lang][key];
  });
}

// =============================================================================
// UTILS
// =============================================================================

function sanitize(str) {
  var div = document.createElement('div');
  div.textContent = str;
  return div.innerHTML;
}

function isInsideGrist() {
  try { return window.self !== window.top; } catch (e) { return true; }
}

// =============================================================================
// TOAST & MODAL
// =============================================================================

function showToast(message, type) {
  var container = document.getElementById('toast-container');
  var toast = document.createElement('div');
  toast.className = 'toast toast-' + (type || 'info');
  toast.textContent = message;
  container.appendChild(toast);
  setTimeout(function() {
    toast.style.opacity = '0';
    toast.style.transition = 'opacity 0.3s';
    setTimeout(function() { toast.remove(); }, 300);
  }, 3500);
}

var modalResolve = null;
function showModal(title, body) {
  document.getElementById('modal-title').textContent = title;
  document.getElementById('modal-body').innerHTML = body;
  document.getElementById('modal-overlay').classList.remove('hidden');
  return new Promise(function(resolve) {
    modalResolve = resolve;
  });
}
function closeModal(result) {
  document.getElementById('modal-overlay').classList.add('hidden');
  if (modalResolve) { modalResolve(result || false); modalResolve = null; }
}

// =============================================================================
// STATE
// =============================================================================

var allTables = [];
var selectedTable = '';
var tableColumns = [];
var tableData = null;       // { col: [...], ... } - ALL data from table
var filteredRecords = [];   // Records filtered by "Select By" (from grist.onRecords)
var availableViews = [];    // Views available for the selected table
var currentRecordIndex = 0;
// Version affichée en pied de page. À incrémenter en même temps que le ?v= de
// index.html : c'est ce paramètre qui force le navigateur à recharger le script,
// et la pastille qui permet de vérifier qu'il l'a fait.
var WIDGET_VERSION = 'v2';
function showWidgetVersion() {
  ['widget-version', 'widget-version-titre'].forEach(function (id) {
    var el = document.getElementById(id);
    if (el) el.textContent = WIDGET_VERSION;
  });
}
showWidgetVersion();
// Le pied de page est placé après ce script dans la page : il n'existe pas encore
// à ce stade, d'où un second passage une fois le document entièrement lu.
document.addEventListener('DOMContentLoaded', showWidgetVersion);

var templateHtml = '';
var editorInstance = null;
var TEMPLATE_STORAGE_KEY = 'grist_doc_template_';
var pdfCancelled = false;

// =============================================================================
// TABS
// =============================================================================

function switchTab(tabId) {
  document.querySelectorAll('.tab-btn').forEach(function(btn) {
    btn.classList.toggle('active', btn.getAttribute('data-tab') === tabId);
  });
  document.querySelectorAll('.tab-content').forEach(function(tc) {
    tc.classList.toggle('active', tc.id === 'tab-' + tabId);
  });
  
  // Show/hide fixed bars based on tab
  var fixedVarBar = document.getElementById('fixed-var-bar');
  var fixedBottomBar = document.querySelector('.fixed-bottom-bar');
  if (tabId === 'editor') {
    if (fixedVarBar) fixedVarBar.style.display = 'block';
    if (fixedBottomBar) fixedBottomBar.style.display = 'block';
  } else {
    if (fixedVarBar) fixedVarBar.style.display = 'none';
    if (fixedBottomBar) fixedBottomBar.style.display = 'none';
  }
  
  if (tabId === 'preview') {
    renderPreview();
  }
  if (tabId === 'pdf') {
    refreshPdfTemplateList();
  }
}

// =============================================================================
// INIT
// =============================================================================

if (!isInsideGrist()) {
  document.getElementById('not-in-grist').classList.remove('hidden');
  document.getElementById('main-content').classList.add('hidden');
} else {
  (async function init() {
    try {
      await grist.ready({ requiredAccess: 'full' });
      console.log('Doc Template widget ready');

      // Initialize editor FIRST so it's ready when we load templates
      initEditor();
      
      
      // Show fixed bars for editor tab (default tab)
      var fixedVarBar = document.getElementById('fixed-var-bar');
      var fixedBottomBar = document.querySelector('.fixed-bottom-bar');
      if (fixedVarBar) fixedVarBar.style.display = 'block';
      if (fixedBottomBar) fixedBottomBar.style.display = 'block';

      // Restore draft immediately after editor init
      try {
        var draft = await grist.widgetApi.getOption('editorDraft');
        console.log('Draft from options:', draft ? draft.substring(0, 50) + '...' : 'null');
        if (draft && editorInstance) {
          setEditorHtml(draft);
          templateHtml = draft;
          console.log('Draft restored at startup');
        }
      } catch (e) {
        console.warn('Could not restore draft:', e);
      }

      // Listen for widget options (template stored in Grist)
      grist.onOptions(function(options) {
        if (options && options.template && selectedTable) {
          var key = 'template_' + selectedTable;
          if (options[key]) {
            setEditorHtml(options[key]);
            templateHtml = options[key];
            console.log('Template loaded from Grist options for', selectedTable);
          }
        }
      });

      // Listen for filtered records from "Select By" configuration
      grist.onRecords(function(records) {
        console.log('Received filtered records from Select By:', records.length);
        filteredRecords = records || [];
      });

      // Load tables and restore selection
      await loadTables();
      
      // Load saved templates list
      await refreshTemplateList();
      console.log('Template list refreshed at startup');
    } catch (error) {
      console.error('Init error:', error);
    }
  })();
}

// =============================================================================
// LOAD TABLES
// =============================================================================

async function loadTables() {
  var loading = document.getElementById('table-loading');
  loading.classList.remove('hidden');
  try {
    var tables = await grist.docApi.listTables();
    allTables = tables.filter(function(t) {
      return !t.startsWith('_grist_') && !t.startsWith('GristHidden_');
    });
    var select = document.getElementById('table-select');
    select.innerHTML = '<option value="">' + t('selectTableOption') + '</option>';
    for (var i = 0; i < allTables.length; i++) {
      var opt = document.createElement('option');
      opt.value = allTables[i];
      opt.textContent = allTables[i];
      select.appendChild(opt);
    }
    
    // Restore previously selected table
    try {
      var savedTable = await grist.widgetApi.getOption('selectedTable');
      if (savedTable && allTables.indexOf(savedTable) !== -1) {
        select.value = savedTable;
        await onTableChange(true); // true = skip saving again
      }
    } catch (e) {
      console.warn('Could not restore selected table:', e);
    }
  } catch (error) {
    console.error('Error loading tables:', error);
  } finally {
    loading.classList.add('hidden');
  }
}

async function onTableChange(skipSave) {
  var select = document.getElementById('table-select');
  selectedTable = select.value;
  if (!selectedTable) {
    tableColumns = [];
    tableData = null;
    document.getElementById('var-panel').classList.add('hidden');
    return;
  }

  try {
    var data = await grist.docApi.fetchTable(selectedTable);
    tableData = data;
    tableColumns = Object.keys(data).filter(function(c) {
      return c !== 'id' && c !== 'manualSort' && !c.startsWith('gristHelper_');
    });
    
    // Fetch column metadata to detect Reference columns
    await loadColumnMetadata(selectedTable);
    // Resolve reference values
    await resolveReferences();
    // Load available views for this table
    await loadViewsForTable(selectedTable);
    
    renderVariableChips();
    document.getElementById('var-panel').classList.remove('hidden');

    // Save selected table to widget options (persist across page changes)
    if (!skipSave) {
      try {
        await grist.widgetApi.setOption('selectedTable', selectedTable);
      } catch (e) {
        console.warn('Could not save selected table:', e);
      }
    }

    // Load saved template for this table (only if editor is empty)
    if (!getEditorHtml().trim()) {
      loadSavedTemplate();
    }

    currentRecordIndex = 0;
  } catch (error) {
    console.error('Error loading table data:', error);
    showToast(t('importError') + error.message, 'error');
  }
}

// Auto-save editor content periodically
var autoSaveTimer = null;
function scheduleAutoSave() {
  if (autoSaveTimer) clearTimeout(autoSaveTimer);
  autoSaveTimer = setTimeout(async function() {
    if (editorInstance) {
      var content = getEditorHtml();
      if (content && content.trim()) {
        try {
          await grist.widgetApi.setOption('editorDraft', content);
          console.log('Editor draft auto-saved');
        } catch (e) {}
      }
    }
  }, 2000); // Save 2 seconds after last change
}

// =============================================================================
// LOAD VIEWS FOR TABLE
// =============================================================================

async function loadViewsForTable(tableName) {
  availableViews = [];
  try {
    // Fetch views and view sections from Grist system tables
    var viewsData = await grist.docApi.fetchTable('_grist_Views');
    var sectionsData = await grist.docApi.fetchTable('_grist_Views_section');
    var tablesData = await grist.docApi.fetchTable('_grist_Tables');
    
    // Fetch _grist_Filters table (where Grist stores saved filters)
    var filtersData = null;
    try {
      filtersData = await grist.docApi.fetchTable('_grist_Filters');
    } catch (e) {
      console.log('_grist_Filters not available:', e.message);
    }
    
    // Find table ID for the selected table
    var tableId = null;
    if (tablesData && tablesData.id) {
      for (var i = 0; i < tablesData.id.length; i++) {
        if (tablesData.tableId[i] === tableName) {
          tableId = tablesData.id[i];
          break;
        }
      }
    }
    if (!tableId) return;
    
    // Build a map of sectionId -> filters from _grist_Filters
    var sectionFiltersFromGrist = {}; // sectionId -> [{colRef, filter}]
    if (filtersData && filtersData.id) {
      for (var i = 0; i < filtersData.id.length; i++) {
        var sectionRef = filtersData.viewSectionRef[i];
        var colRef = filtersData.colRef[i];
        var filterJson = filtersData.filter[i];
        
        if (!sectionFiltersFromGrist[sectionRef]) {
          sectionFiltersFromGrist[sectionRef] = [];
        }
        sectionFiltersFromGrist[sectionRef].push({
          colRef: colRef,
          filter: filterJson
        });
      }
    }
    
    // Find all view sections that use this table
    var viewIdsWithTable = new Set();
    var sectionFilters = {}; // sectionId -> filters array
    var sectionToView = {}; // sectionId -> viewId
    
    if (sectionsData && sectionsData.id) {
      for (var i = 0; i < sectionsData.id.length; i++) {
        if (sectionsData.tableRef && sectionsData.tableRef[i] === tableId) {
          var viewId = sectionsData.parentId ? sectionsData.parentId[i] : null;
          var sectionId = sectionsData.id[i];
          if (viewId) {
            viewIdsWithTable.add(viewId);
            sectionToView[sectionId] = viewId;
            
            // Get filters from _grist_Filters for this section
            if (sectionFiltersFromGrist[sectionId]) {
              sectionFilters[sectionId] = sectionFiltersFromGrist[sectionId];
            }
          }
        }
      }
    }
    
    // Build list of views with their names and filters
    if (viewsData && viewsData.id) {
      for (var i = 0; i < viewsData.id.length; i++) {
        var viewId = viewsData.id[i];
        if (viewIdsWithTable.has(viewId)) {
          var viewName = viewsData.name ? viewsData.name[i] : 'View ' + viewId;
          
          // Find filters for this view (from any of its sections)
          var viewFilters = null;
          var viewSectionId = null;
          for (var secId in sectionToView) {
            if (sectionToView[secId] === viewId && sectionFilters[secId]) {
              viewFilters = sectionFilters[secId];
              viewSectionId = secId;
              break;
            }
          }
          
          availableViews.push({
            id: viewId,
            name: viewName,
            filters: viewFilters,
            sectionId: viewSectionId
          });
        }
      }
    }
    
    console.log('Available views for table', tableName, ':', availableViews);
  } catch (error) {
    console.error('Error loading views:', error);
  }
}

// =============================================================================
// REFERENCE RESOLUTION
// =============================================================================

async function loadColumnMetadata(tableName) {
  columnMetadata = {};
  columnIdToName = {};
  try {
    // Fetch _grist_Tables_column to get column types
    var colData = await grist.docApi.fetchTable('_grist_Tables_column');
    var tablesData = await grist.docApi.fetchTable('_grist_Tables');
    
    // Build global column ID -> name mapping (for all tables)
    for (var j = 0; j < colData.id.length; j++) {
      columnIdToName[colData.id[j]] = colData.colId[j];
    }
    
    // Find table ID
    var tableId = null;
    for (var i = 0; i < tablesData.id.length; i++) {
      if (tablesData.tableId[i] === tableName) {
        tableId = tablesData.id[i];
        break;
      }
    }
    if (!tableId) return;
    
    // Get columns for this table
    for (var i = 0; i < colData.id.length; i++) {
      if (colData.parentId[i] === tableId) {
        var colId = colData.colId[i];
        var colType = colData.type[i];
        var displayCol = colData.displayCol[i];
        var visibleColId = colData.visibleCol[i];
        
        // Resolve visibleCol ID to column name
        var visibleColName = visibleColId ? columnIdToName[visibleColId] : null;
        
        columnMetadata[colId] = {
          type: colType,
          displayCol: displayCol,
          visibleCol: visibleColName // Now it's the column NAME, not ID
        };
      }
    }
    console.log('Column metadata loaded:', columnMetadata);
  } catch (e) {
    console.warn('Could not load column metadata:', e);
  }
}

async function resolveReferences() {
  if (!tableData || !columnMetadata) return;
  
  for (var colName in columnMetadata) {
    var meta = columnMetadata[colName];
    if (!meta.type) continue;
    
    // Check if it's a Reference or ReferenceList column
    var refMatch = meta.type.match(/^Ref:(.+)$/);
    var refListMatch = meta.type.match(/^RefList:(.+)$/);
    
    if (refMatch || refListMatch) {
      var refTableName = refMatch ? refMatch[1] : refListMatch[1];
      
      // Fetch the referenced table if not cached
      if (!referenceTables[refTableName]) {
        try {
          referenceTables[refTableName] = await grist.docApi.fetchTable(refTableName);
          console.log('Fetched reference table:', refTableName);
          
          // Build display values map using visibleCol from the reference column metadata
          // This is the column Grist uses to display reference values
          referenceDisplayValues[refTableName] = { byVisibleCol: {}, byFirstTextCol: {} };
          var refData = referenceTables[refTableName];
          
          // Use visibleCol from metadata if available, otherwise find display column
          var visibleColName = meta.visibleCol || findDisplayColumn(refData, null);
          
          // Also find the first text column (often contains identifiers like "DUMZ 60")
          var firstTextCol = null;
          for (var colKey in refData) {
            if (colKey !== 'id' && colKey !== 'manualSort' && !colKey.startsWith('gristHelper_')) {
              if (refData[colKey] && refData[colKey].length > 0 && typeof refData[colKey][0] === 'string') {
                firstTextCol = colKey;
                break;
              }
            }
          }
          
          if (refData.id) {
            for (var k = 0; k < refData.id.length; k++) {
              if (visibleColName && refData[visibleColName]) {
                referenceDisplayValues[refTableName].byVisibleCol[refData.id[k]] = refData[visibleColName][k];
              }
              if (firstTextCol && refData[firstTextCol] && firstTextCol !== visibleColName) {
                referenceDisplayValues[refTableName].byFirstTextCol[refData.id[k]] = refData[firstTextCol][k];
              }
            }
            console.log('Built reference display map for', refTableName, '- visibleCol:', visibleColName, ', firstTextCol:', firstTextCol);
          }
        } catch (e) {
          console.warn('Could not fetch reference table:', refTableName, e);
          continue;
        }
      }
      
      var refTable = referenceTables[refTableName];
      if (!refTable || !tableData[colName]) continue;
      
      // Find the display column (usually the first text column or rowId)
      var displayColName = findDisplayColumn(refTable, meta.visibleCol);
      
      // Replace IDs with display values
      var resolvedValues = [];
      for (var i = 0; i < tableData[colName].length; i++) {
        var refId = tableData[colName][i];
        if (refListMatch && Array.isArray(refId)) {
          // ReferenceList: array of IDs
          var names = [];
          for (var j = 0; j < refId.length; j++) {
            var name = lookupRefValue(refTable, refId[j], displayColName);
            if (name) names.push(name);
          }
          resolvedValues.push(names.join(', '));
        } else if (refId && typeof refId === 'number' && refId !== 0) {
          // Single Reference (0 means empty reference)
          var displayValue = lookupRefValue(refTable, refId, displayColName);
          resolvedValues.push(displayValue || refId);
        } else if (refId === 0 || refId === null || refId === undefined) {
          // Empty reference
          resolvedValues.push('');
        } else {
          resolvedValues.push(refId);
        }
      }
      tableData[colName] = resolvedValues;
      console.log('Resolved references for', colName, ':', resolvedValues.slice(0, 3));
    }
  }
}

function findDisplayColumn(refTable, visibleColId) {
  // If visibleCol is specified, try to find it
  if (visibleColId) {
    // visibleCol is a column ID, we need to find the column name
    // For now, just use common display columns
  }
  
  // Try common display column names
  var commonNames = ['Nom_complet', 'Nom complet', 'nom_complet', 'Name', 'name', 'Nom', 'nom', 'Label', 'label', 'Title', 'title'];
  for (var i = 0; i < commonNames.length; i++) {
    if (refTable[commonNames[i]]) return commonNames[i];
  }
  
  // Fallback: find first text column (not id, not manualSort)
  for (var col in refTable) {
    if (col !== 'id' && col !== 'manualSort' && !col.startsWith('gristHelper_')) {
      if (refTable[col] && refTable[col].length > 0 && typeof refTable[col][0] === 'string') {
        return col;
      }
    }
  }
  
  return null;
}

function lookupRefValue(refTable, refId, displayColName) {
  if (!refTable || !refTable.id || !displayColName) return null;
  
  var idx = refTable.id.indexOf(refId);
  if (idx >= 0 && refTable[displayColName]) {
    return refTable[displayColName][idx];
  }
  return null;
}


// =============================================================================
// VARIABLE CHIPS
// =============================================================================

function renderVariableChips() {
  var html = '';
  
  // Add loop syntax helper chip
  html += '<span class="var-chip" style="background:#fef3c7;color:#92400e;border:1px solid #fcd34d;" onclick="insertLoopSyntax()" title="' + t('loopExample') + '">';
  html += '🔄 ' + t('loopHint');
  html += '</span>';
  
  // Add table with loop helper chip
  html += '<span class="var-chip" style="background:#dbeafe;color:#1e40af;border:1px solid #93c5fd;" onclick="insertTableWithLoop()" title="' + t('tableLoopHint') + '">';
  html += '📊 ' + t('tableLoopBtn');
  html += '</span>';
  
  // Add image insertion helper chip
  html += '<span class="var-chip" style="background:#dcfce7;color:#166534;border:1px solid #86efac;" onclick="insertImageVariable()" title="' + (currentLang === 'fr' ? 'Insérer une image depuis une colonne' : 'Insert image from column') + '">';
  html += '🖼️ ' + (currentLang === 'fr' ? 'Image' : 'Image');
  html += '</span>';
  
  for (var i = 0; i < tableColumns.length; i++) {
    var col = tableColumns[i];
    html += '<span class="var-chip" onclick="insertVariable(\'' + sanitize(col) + '\')">';
    html += '{{' + sanitize(col) + '}}';
    html += '</span>';
  }
  document.getElementById('var-chips').innerHTML = html;
}

// Insert image variable with column selection dialog
function insertImageVariable() {
  if (!editorInstance) return;
  
  restoreEditorSelection();
  
  // Build column options
  var colOptions = tableColumns.map(function(col) {
    return '<option value="' + col + '">' + col + '</option>';
  }).join('');
  
  var dialog = document.createElement('div');
  dialog.style.cssText = 'position:fixed;top:50%;left:50%;transform:translate(-50%,-50%);background:white;padding:20px;border-radius:8px;box-shadow:0 4px 20px rgba(0,0,0,0.3);z-index:10000;min-width:300px;';
  dialog.innerHTML = '\
    <h3 style="margin:0 0 15px 0;font-size:1.1em;">' + (currentLang === 'fr' ? 'Insérer une image' : 'Insert Image') + '</h3>\
    <div style="margin-bottom:12px;">\
      <label style="display:block;margin-bottom:4px;font-weight:500;">' + (currentLang === 'fr' ? 'Colonne contenant l\'image' : 'Column containing image') + '</label>\
      <select id="img-column" style="width:100%;padding:8px;border:1px solid #e2e8f0;border-radius:4px;">\
        ' + colOptions + '\
      </select>\
    </div>\
    <div style="margin-bottom:12px;">\
      <label style="display:block;margin-bottom:4px;font-weight:500;">' + (currentLang === 'fr' ? 'Largeur (optionnel)' : 'Width (optional)') + '</label>\
      <input type="number" id="img-width" placeholder="200" style="width:100%;padding:8px;border:1px solid #e2e8f0;border-radius:4px;">\
      <small style="color:#64748b;font-size:11px;">' + (currentLang === 'fr' ? 'En pixels. Vide = taille originale' : 'In pixels. Empty = original size') + '</small>\
    </div>\
    <div style="background:#f0fdf4;border:1px solid #86efac;border-radius:4px;padding:10px;margin-bottom:12px;font-size:12px;">\
      <strong>' + (currentLang === 'fr' ? 'Formats supportés :' : 'Supported formats:') + '</strong><br>\
      • URL web (https://...)<br>\
      • Attachments Grist<br>\
      • Chemin + URL base (config PDF)\
    </div>\
    <div style="display:flex;gap:10px;">\
      <button id="img-insert" style="flex:1;padding:10px;background:#22c55e;color:white;border:none;border-radius:6px;cursor:pointer;">' + (currentLang === 'fr' ? 'Insérer' : 'Insert') + '</button>\
      <button id="img-cancel" style="flex:1;padding:10px;background:#f1f5f9;border:none;border-radius:6px;cursor:pointer;">' + (currentLang === 'fr' ? 'Annuler' : 'Cancel') + '</button>\
    </div>\
  ';
  
  var overlay = document.createElement('div');
  overlay.style.cssText = 'position:fixed;top:0;left:0;right:0;bottom:0;background:rgba(0,0,0,0.3);z-index:9999;';
  
  document.body.appendChild(overlay);
  document.body.appendChild(dialog);
  
  dialog.querySelector('#img-insert').addEventListener('click', function() {
    var col = dialog.querySelector('#img-column').value;
    var width = dialog.querySelector('#img-width').value;
    
    var syntax = '{{IMG:' + col + (width ? ':' + width : '') + '}}';
    editorInstance.selection.insertHTML('<span style="background:#dcfce7;color:#166534;padding:2px 6px;border-radius:4px;">' + syntax + '</span>');
    
    document.body.removeChild(dialog);
    document.body.removeChild(overlay);
  });
  
  dialog.querySelector('#img-cancel').addEventListener('click', function() {
    document.body.removeChild(dialog);
    document.body.removeChild(overlay);
  });
  
  overlay.addEventListener('click', function() {
    document.body.removeChild(dialog);
    document.body.removeChild(overlay);
  });
}

function insertLoopSyntax() {
  if (!editorInstance) return;
  
  // Restore cursor position if it was saved
  restoreEditorSelection();
  
  var exampleCol = tableColumns.length > 0 ? tableColumns[0] : 'Colonne';
  var placeholder = currentLang === 'fr' ? 'Contenu répété ici...' : 'Repeated content here...';
  
  // Simple text-based loop - easier to edit
  var loopHtml = '<p>{{#each ' + exampleCol + '=Valeur}}</p>' +
    '<p>' + placeholder + '</p>' +
    '<p>{{/each}}</p>';
  
  editorInstance.selection.insertHTML(loopHtml);
  showToast(t('loopSyntax') + ' ' + (currentLang === 'fr' ? 'inséré' : 'inserted'), 'info');
}

function getUniqueValuesForColumn(colName) {
  if (!tableData || !tableData[colName]) return [];
  var values = tableData[colName];
  var unique = [];
  var seen = {};
  
  // Check if this is a date column
  var meta = columnMetadata[colName];
  var isDateColumn = meta && meta.type && (meta.type === 'Date' || meta.type === 'DateTime');
  
  // Add resolved values from tableData (current table rows)
  for (var i = 0; i < values.length; i++) {
    var val = values[i];
    if (val !== null && val !== undefined && val !== '' && !seen[val]) {
      // Format dates for display
      var displayVal = val;
      if (isDateColumn && typeof val === 'number') {
        var date = new Date(val * 1000);
        displayVal = date.toLocaleDateString(currentLang === 'fr' ? 'fr-FR' : 'en-US');
      }
      if (!seen[displayVal]) {
        seen[displayVal] = true;
        unique.push(displayVal);
      }
    }
  }
  
  // For reference columns, add ALL values from the reference table
  var meta = columnMetadata[colName];
  if (meta && meta.type) {
    var refMatch = meta.type.match(/^Ref:(.+)$/);
    if (refMatch) {
      var refTableName = refMatch[1];
      var refDisplayData = referenceDisplayValues[refTableName];
      if (refDisplayData) {
        // Add values from visibleCol (the display column configured in Grist)
        if (refDisplayData.byVisibleCol) {
          for (var refId in refDisplayData.byVisibleCol) {
            var refVal = refDisplayData.byVisibleCol[refId];
            if (refVal && !seen[refVal]) {
              seen[refVal] = true;
              unique.push(refVal);
            }
          }
        }
        // Also add values from first text column (often contains identifiers like "DUMZ 60")
        if (refDisplayData.byFirstTextCol) {
          for (var refId2 in refDisplayData.byFirstTextCol) {
            var refVal2 = refDisplayData.byFirstTextCol[refId2];
            if (refVal2 && !seen[refVal2]) {
              seen[refVal2] = true;
              unique.push(refVal2);
            }
          }
        }
      }
    }
  }
  
  return unique.sort();
}

function updateLoopValueOptions() {
  var colSelect = document.getElementById('loop-filter-col');
  var valSelect = document.getElementById('loop-filter-val-select');
  if (!colSelect || !valSelect) return;
  
  var colName = colSelect.value;
  var uniqueVals = getUniqueValuesForColumn(colName);
  
  valSelect.innerHTML = '<option value="">' + (currentLang === 'fr' ? '-- Choisir une valeur --' : '-- Choose a value --') + '</option>';
  for (var i = 0; i < uniqueVals.length; i++) {
    var opt = document.createElement('option');
    opt.value = uniqueVals[i];
    opt.textContent = uniqueVals[i];
    valSelect.appendChild(opt);
  }
}

// Cache for linked table metadata
var linkedTableMetadata = {};

async function updateLinkedTableColumns() {
  var tableSelect = document.getElementById('loop-linked-table');
  var refColSelect = document.getElementById('loop-linked-ref-col');
  var colsContainer = document.getElementById('linked-cols-container');
  var colsCheckboxes = document.getElementById('linked-cols-checkboxes');
  
  if (!tableSelect || !refColSelect || !colsCheckboxes) return;
  
  var linkedTableName = tableSelect.value;
  if (!linkedTableName) {
    refColSelect.innerHTML = '<option value="">' + (currentLang === 'fr' ? '-- Choisir la colonne Ref --' : '-- Choose Ref column --') + '</option>';
    colsCheckboxes.innerHTML = '';
    if (colsContainer) colsContainer.style.display = 'none';
    return;
  }
  
  try {
    // Fetch column metadata for the linked table
    var colData = await grist.docApi.fetchTable('_grist_Tables_column');
    var tablesData = await grist.docApi.fetchTable('_grist_Tables');
    
    // Find table ID
    var tableId = null;
    for (var i = 0; i < tablesData.id.length; i++) {
      if (tablesData.tableId[i] === linkedTableName) {
        tableId = tablesData.id[i];
        break;
      }
    }
    if (!tableId) return;
    
    // Get columns for this table
    var linkedCols = [];
    var refCols = [];
    for (var i = 0; i < colData.id.length; i++) {
      if (colData.parentId[i] === tableId) {
        var colId = colData.colId[i];
        var colType = colData.type[i];
        
        // Skip internal columns
        if (colId.startsWith('gristHelper_') || colId === 'manualSort') continue;
        
        linkedCols.push(colId);
        
        // Check if it's a Ref column pointing to the selected table
        if (colType && colType.startsWith('Ref:') && colType === 'Ref:' + selectedTable) {
          refCols.push(colId);
        }
      }
    }
    
    // Populate reference column dropdown
    refColSelect.innerHTML = '<option value="">' + (currentLang === 'fr' ? '-- Choisir la colonne Ref --' : '-- Choose Ref column --') + '</option>';
    for (var r = 0; r < refCols.length; r++) {
      var opt = document.createElement('option');
      opt.value = refCols[r];
      opt.textContent = refCols[r] + ' (→ ' + selectedTable + ')';
      refColSelect.appendChild(opt);
    }
    
    // If no ref columns found, show a message
    if (refCols.length === 0) {
      var noRefOpt = document.createElement('option');
      noRefOpt.value = '';
      noRefOpt.textContent = currentLang === 'fr' ? '⚠️ Aucune colonne Ref vers ' + selectedTable : '⚠️ No Ref column to ' + selectedTable;
      refColSelect.appendChild(noRefOpt);
    }
    
    // Populate columns checkboxes
    colsCheckboxes.innerHTML = '';
    for (var c = 0; c < linkedCols.length; c++) {
      var checked = c < 5 ? 'checked' : '';
      var label = document.createElement('label');
      label.style.cssText = 'display:block;margin-bottom:5px;cursor:pointer;';
      label.innerHTML = '<input type="checkbox" value="' + linkedCols[c] + '" ' + checked + ' style="margin-right:8px;">' + linkedCols[c];
      colsCheckboxes.appendChild(label);
    }
    
    if (colsContainer) colsContainer.style.display = 'block';
    
    // Cache metadata
    linkedTableMetadata[linkedTableName] = { columns: linkedCols, refColumns: refCols };
    
  } catch (error) {
    console.error('Error loading linked table columns:', error);
  }
}

async function updateEditLinkedTableColumns() {
  var tableSelect = document.getElementById('edit-linked-table');
  var refColSelect = document.getElementById('edit-linked-ref-col');
  
  if (!tableSelect || !refColSelect) return;
  
  var linkedTableName = tableSelect.value;
  if (!linkedTableName) {
    refColSelect.innerHTML = '<option value="">' + (currentLang === 'fr' ? '-- Choisir la colonne Ref --' : '-- Choose Ref column --') + '</option>';
    return;
  }
  
  // Keep current value if exists
  var currentValue = refColSelect.value;
  
  try {
    // Fetch column metadata for the linked table
    var colData = await grist.docApi.fetchTable('_grist_Tables_column');
    var tablesData = await grist.docApi.fetchTable('_grist_Tables');
    
    // Find table ID
    var tableId = null;
    for (var i = 0; i < tablesData.id.length; i++) {
      if (tablesData.tableId[i] === linkedTableName) {
        tableId = tablesData.id[i];
        break;
      }
    }
    if (!tableId) return;
    
    // Get ref columns for this table
    var refCols = [];
    for (var i = 0; i < colData.id.length; i++) {
      if (colData.parentId[i] === tableId) {
        var colId = colData.colId[i];
        var colType = colData.type[i];
        
        // Check if it's a Ref column pointing to the selected table
        if (colType && colType.startsWith('Ref:') && colType === 'Ref:' + selectedTable) {
          refCols.push(colId);
        }
      }
    }
    
    // Populate reference column dropdown
    refColSelect.innerHTML = '<option value="">' + (currentLang === 'fr' ? '-- Choisir la colonne Ref --' : '-- Choose Ref column --') + '</option>';
    for (var r = 0; r < refCols.length; r++) {
      var opt = document.createElement('option');
      opt.value = refCols[r];
      opt.textContent = refCols[r] + ' (→ ' + selectedTable + ')';
      if (refCols[r] === currentValue) opt.selected = true;
      refColSelect.appendChild(opt);
    }
    
    // If no ref columns found, show a message
    if (refCols.length === 0) {
      var noRefOpt = document.createElement('option');
      noRefOpt.value = '';
      noRefOpt.textContent = currentLang === 'fr' ? '⚠️ Aucune colonne Ref vers ' + selectedTable : '⚠️ No Ref column to ' + selectedTable;
      refColSelect.appendChild(noRefOpt);
    }
    
  } catch (error) {
    console.error('Error loading linked table columns:', error);
  }
}

function updateEditLoopValueOptions() {
  var colSelect = document.getElementById('edit-loop-filter-col');
  var valSelect = document.getElementById('edit-loop-filter-val-select');
  if (!colSelect || !valSelect) return;
  
  var colName = colSelect.value;
  var uniqueVals = getUniqueValuesForColumn(colName);
  
  valSelect.innerHTML = '<option value="">' + (currentLang === 'fr' ? '-- Choisir une valeur --' : '-- Choose a value --') + '</option>';
  for (var i = 0; i < uniqueVals.length; i++) {
    var opt = document.createElement('option');
    opt.value = uniqueVals[i];
    opt.textContent = uniqueVals[i];
    valSelect.appendChild(opt);
  }
}

function insertTableWithLoop() {
  if (!editorInstance) return;
  
  // Restore cursor position if it was saved
  restoreEditorSelection();
  
  // Build column selector options
  var colOptions = '';
  for (var i = 0; i < tableColumns.length; i++) {
    colOptions += '<option value="' + tableColumns[i] + '">' + tableColumns[i] + '</option>';
  }
  
  // Build view selector options
  var viewOptions = '<option value="">' + (currentLang === 'fr' ? '-- Choisir une vue --' : '-- Choose a view --') + '</option>';
  for (var v = 0; v < availableViews.length; v++) {
    var viewName = availableViews[v].name;
    var viewId = availableViews[v].id;
    var hasFilters = availableViews[v].filters ? ' 🔍' : '';
    viewOptions += '<option value="' + viewId + '">' + viewName + hasFilters + '</option>';
  }
  
  var viewLinkedHelp = currentLang === 'fr' 
    ? '💡 Utilise les lignes visibles via "Sélectionner par" (panneau Grist à droite)'
    : '💡 Uses visible rows via "Select By" (Grist panel on the right)';
  
  var viewSelectHelp = currentLang === 'fr'
    ? '💡 Sélectionnez une vue existante pour utiliser ses filtres'
    : '💡 Select an existing view to use its filters';
  
  var linkedTableHelp = currentLang === 'fr'
    ? '💡 Affiche les lignes d\'une autre table liées à l\'enregistrement courant (ex: Facture_details liée à Facture)'
    : '💡 Shows rows from another table linked to the current record (e.g., Invoice_details linked to Invoice)';
  
  // Build table selector options (all tables except current)
  var tableOptions = '<option value="">' + (currentLang === 'fr' ? '-- Choisir une table --' : '-- Choose a table --') + '</option>';
  for (var t = 0; t < allTables.length; t++) {
    if (allTables[t] !== selectedTable) {
      tableOptions += '<option value="' + allTables[t] + '">' + allTables[t] + '</option>';
    }
  }
  
  var formHtml = '<div style="text-align:left;">' +
    '<div style="margin-bottom:15px;">' +
    '<label style="display:block;margin-bottom:8px;font-weight:600;">' + (currentLang === 'fr' ? 'Type de tableau :' : 'Table type:') + '</label>' +
    '<label style="display:block;margin-bottom:5px;cursor:pointer;">' +
    '<input type="radio" name="loop-type" value="view" checked style="margin-right:8px;">' +
    (currentLang === 'fr' ? 'Lié à la vue courante' : 'Linked to current view') + '</label>' +
    '<p style="margin:0 0 10px 24px;font-size:0.85em;color:#6b7280;">' + viewLinkedHelp + '</p>' +
    '<label style="display:block;margin-bottom:5px;cursor:pointer;">' +
    '<input type="radio" name="loop-type" value="viewselect" style="margin-right:8px;">' +
    (currentLang === 'fr' ? 'Lié à une vue filtrée' : 'Linked to a filtered view') + '</label>' +
    '<p style="margin:0 0 10px 24px;font-size:0.85em;color:#6b7280;">' + viewSelectHelp + '</p>' +
    '<label style="display:block;margin-bottom:5px;cursor:pointer;">' +
    '<input type="radio" name="loop-type" value="linkedtable" style="margin-right:8px;">' +
    (currentLang === 'fr' ? 'Lié à une table externe' : 'Linked to external table') + '</label>' +
    '<p style="margin:0 0 10px 24px;font-size:0.85em;color:#6b7280;">' + linkedTableHelp + '</p>' +
    '<label style="display:block;margin-bottom:5px;cursor:pointer;">' +
    '<input type="radio" name="loop-type" value="filter" style="margin-right:8px;">' +
    (currentLang === 'fr' ? 'Avec filtre manuel' : 'With manual filter') + '</label>' +
    '</div>' +
    '<div id="view-select-options" style="display:none;border:1px solid #e5e7eb;padding:10px;border-radius:6px;margin-bottom:10px;background:#f0fdf4;">' +
    '<label style="display:block;margin-bottom:5px;font-weight:600;">' + (currentLang === 'fr' ? 'Vue à utiliser :' : 'View to use:') + '</label>' +
    '<select id="loop-view-select" style="width:100%;padding:8px;border:1px solid #ccc;border-radius:4px;">' + viewOptions + '</select>' +
    '</div>' +
    '<div id="linked-table-options" style="display:none;border:1px solid #e5e7eb;padding:10px;border-radius:6px;margin-bottom:10px;background:#fef3c7;">' +
    '<div style="margin-bottom:10px;">' +
    '<label style="display:block;margin-bottom:5px;font-weight:600;">' + (currentLang === 'fr' ? 'Table à afficher :' : 'Table to display:') + '</label>' +
    '<select id="loop-linked-table" onchange="updateLinkedTableColumns()" style="width:100%;padding:8px;border:1px solid #ccc;border-radius:4px;">' + tableOptions + '</select>' +
    '</div>' +
    '<div style="margin-bottom:10px;">' +
    '<label style="display:block;margin-bottom:5px;font-weight:600;">' + (currentLang === 'fr' ? 'Colonne de référence (vers ' + selectedTable + ') :' : 'Reference column (to ' + selectedTable + '):') + '</label>' +
    '<select id="loop-linked-ref-col" style="width:100%;padding:8px;border:1px solid #ccc;border-radius:4px;">' +
    '<option value="">' + (currentLang === 'fr' ? '-- Choisir la colonne Ref --' : '-- Choose Ref column --') + '</option>' +
    '</select>' +
    '</div>' +
    '<div id="linked-cols-container" style="display:none;">' +
    '<label style="display:block;margin-bottom:5px;font-weight:600;">' + (currentLang === 'fr' ? 'Colonnes à afficher :' : 'Columns to display:') + '</label>' +
    '<div id="linked-cols-checkboxes" style="max-height:120px;overflow-y:auto;border:1px solid #eee;padding:8px;border-radius:4px;background:white;"></div>' +
    '</div>' +
    '</div>' +
    '<div id="filter-options" style="display:none;border:1px solid #e5e7eb;padding:10px;border-radius:6px;margin-bottom:10px;background:#f9fafb;">' +
    '<div style="margin-bottom:10px;">' +
    '<label style="display:block;margin-bottom:5px;font-weight:600;">' + (currentLang === 'fr' ? 'Colonne à filtrer :' : 'Column to filter:') + '</label>' +
    '<select id="loop-filter-col" onchange="updateLoopValueOptions()" style="width:100%;padding:8px;border:1px solid #ccc;border-radius:4px;">' + colOptions + '</select>' +
    '</div>' +
    '<div style="margin-bottom:10px;">' +
    '<label style="display:block;margin-bottom:5px;font-weight:600;">' + (currentLang === 'fr' ? 'Valeur à rechercher :' : 'Value to search:') + '</label>' +
    '<select id="loop-filter-val-select" style="width:100%;padding:8px;border:1px solid #ccc;border-radius:4px;margin-bottom:5px;">' +
    '<option value="">' + (currentLang === 'fr' ? '-- Choisir une valeur --' : '-- Choose a value --') + '</option>' +
    '</select>' +
    '<input type="text" id="loop-filter-val" placeholder="' + (currentLang === 'fr' ? 'Ou saisir manuellement...' : 'Or type manually...') + '" style="width:100%;padding:8px;border:1px solid #ccc;border-radius:4px;box-sizing:border-box;">' +
    '</div>' +
    '</div>' +
    '<div style="margin-bottom:10px;">' +
    '<label style="display:block;margin-bottom:5px;font-weight:600;">' + (currentLang === 'fr' ? 'Colonnes à afficher :' : 'Columns to display:') + '</label>' +
    '<div id="loop-cols-checkboxes" style="max-height:150px;overflow-y:auto;border:1px solid #eee;padding:8px;border-radius:4px;">';
  
  for (var j = 0; j < tableColumns.length; j++) {
    var checked = j < 5 ? 'checked' : '';
    formHtml += '<label style="display:block;margin-bottom:5px;cursor:pointer;">' +
      '<input type="checkbox" value="' + tableColumns[j] + '" ' + checked + ' style="margin-right:8px;">' +
      tableColumns[j] + '</label>';
  }
  
  formHtml += '</div></div></div>';
  
  // Show modal and initialize value dropdown + radio button handlers
  setTimeout(function() { 
    updateLoopValueOptions();
    // Add event listeners for radio buttons
    var radios = document.querySelectorAll('input[name="loop-type"]');
    radios.forEach(function(radio) {
      radio.addEventListener('change', function() {
        var filterOptions = document.getElementById('filter-options');
        var viewSelectOptions = document.getElementById('view-select-options');
        var linkedTableOptions = document.getElementById('linked-table-options');
        var loopColsSection = document.getElementById('loop-cols-checkboxes');
        if (filterOptions) {
          filterOptions.style.display = this.value === 'filter' ? 'block' : 'none';
        }
        if (viewSelectOptions) {
          viewSelectOptions.style.display = this.value === 'viewselect' ? 'block' : 'none';
        }
        if (linkedTableOptions) {
          linkedTableOptions.style.display = this.value === 'linkedtable' ? 'block' : 'none';
        }
        // Hide main columns section when linkedtable is selected (it has its own)
        if (loopColsSection && loopColsSection.parentElement) {
          loopColsSection.parentElement.style.display = this.value === 'linkedtable' ? 'none' : 'block';
        }
      });
    });
  }, 100);
  
  showModal(currentLang === 'fr' ? '📊 Tableau avec boucle' : '📊 Table with loop', formHtml).then(function(confirmed) {
    if (!confirmed) return;
    
    // Check which type is selected
    var loopType = document.querySelector('input[name="loop-type"]:checked');
    var loopTypeValue = loopType ? loopType.value : 'view';
    
    var filterCol = '';
    var filterVal = '';
    var selectedViewId = '';
    
    var linkedTableName = '';
    var linkedRefCol = '';
    
    if (loopTypeValue === 'filter') {
      filterCol = document.getElementById('loop-filter-col').value;
      // Use dropdown value if selected, otherwise use text input
      var filterValSelect = document.getElementById('loop-filter-val-select');
      var filterValInput = document.getElementById('loop-filter-val');
      filterVal = (filterValSelect && filterValSelect.value) || (filterValInput && filterValInput.value) || (currentLang === 'fr' ? 'Valeur' : 'Value');
    } else if (loopTypeValue === 'viewselect') {
      var viewSelect = document.getElementById('loop-view-select');
      selectedViewId = viewSelect ? viewSelect.value : '';
    } else if (loopTypeValue === 'linkedtable') {
      var linkedTableSelect = document.getElementById('loop-linked-table');
      var linkedRefColSelect = document.getElementById('loop-linked-ref-col');
      linkedTableName = linkedTableSelect ? linkedTableSelect.value : '';
      linkedRefCol = linkedRefColSelect ? linkedRefColSelect.value : '';
    }
    
    // Get selected columns (from linked table if linkedtable type)
    var checkboxes;
    var selectedCols = [];
    if (loopTypeValue === 'linkedtable') {
      checkboxes = document.querySelectorAll('#linked-cols-checkboxes input[type="checkbox"]:checked');
    } else {
      checkboxes = document.querySelectorAll('#loop-cols-checkboxes input[type="checkbox"]:checked');
    }
    checkboxes.forEach(function(cb) { selectedCols.push(cb.value); });
    
    if (selectedCols.length === 0) {
      if (loopTypeValue === 'linkedtable' && linkedTableMetadata[linkedTableName]) {
        selectedCols = linkedTableMetadata[linkedTableName].columns.slice(0, 5);
      } else {
        selectedCols = tableColumns.slice(0, 5);
      }
    }
    
    // Build table HTML
    var headerCells = '';
    var dataCells = '';
    for (var k = 0; k < selectedCols.length; k++) {
      headerCells += '<th style="border:1px solid #ccc;padding:8px;background:#f3f4f6;">' + selectedCols[k] + '</th>';
      dataCells += '<td style="border:1px solid #ccc;padding:8px;">{{' + selectedCols[k] + '}}</td>';
    }
    
    var tableHtml;
    if (loopTypeValue === 'view') {
      // View-linked table: uses <!--LOOP:*--> to show all rows from the current view
      tableHtml = '<table style="border-collapse:collapse;width:100%;margin:10px 0;">' +
        '<thead><tr>' + headerCells + '</tr></thead>' +
        '<tbody>' +
        '<!--LOOP:*-->' +
        '<tr>' + dataCells + '</tr>' +
        '<!--/LOOP-->' +
        '</tbody>' +
        '</table>';
    } else if (loopTypeValue === 'viewselect' && selectedViewId) {
      // View-select table: uses <!--LOOP:VIEW:viewId--> to show rows from selected view
      tableHtml = '<table style="border-collapse:collapse;width:100%;margin:10px 0;">' +
        '<thead><tr>' + headerCells + '</tr></thead>' +
        '<tbody>' +
        '<!--LOOP:VIEW:' + selectedViewId + '-->' +
        '<tr>' + dataCells + '</tr>' +
        '<!--/LOOP-->' +
        '</tbody>' +
        '</table>';
    } else if (loopTypeValue === 'linkedtable' && linkedTableName && linkedRefCol) {
      // Linked table: uses <!--LOOP:TABLE:tableName:refColumn--> to show rows from linked table
      tableHtml = '<table style="border-collapse:collapse;width:100%;margin:10px 0;">' +
        '<thead><tr>' + headerCells + '</tr></thead>' +
        '<tbody>' +
        '<!--LOOP:TABLE:' + linkedTableName + ':' + linkedRefCol + '-->' +
        '<tr>' + dataCells + '</tr>' +
        '<!--/LOOP-->' +
        '</tbody>' +
        '</table>';
    } else {
      // Filtered table
      tableHtml = '<table style="border-collapse:collapse;width:100%;margin:10px 0;">' +
        '<thead><tr>' + headerCells + '</tr></thead>' +
        '<tbody>' +
        '<!--LOOP:' + filterCol + '=' + filterVal + '-->' +
        '<tr>' + dataCells + '</tr>' +
        '<!--/LOOP-->' +
        '</tbody>' +
        '</table>';
    }
    
    editorInstance.selection.insertHTML(tableHtml);
    showToast(currentLang === 'fr' ? 'Tableau avec boucle inséré' : 'Table with loop inserted', 'info');
  });
}

// Store last cursor position before clicking outside editor
var lastEditorRange = null;

function saveEditorSelection() {
  if (!editorInstance) return;
  try {
    var sel = editorInstance.selection;
    if (sel && sel.sel && sel.sel.rangeCount > 0) {
      lastEditorRange = sel.sel.getRangeAt(0).cloneRange();
    }
  } catch (e) {
    // Ignore errors
  }
}

function restoreEditorSelection() {
  if (!editorInstance || !lastEditorRange) return false;
  try {
    editorInstance.focus();
    var sel = window.getSelection();
    sel.removeAllRanges();
    sel.addRange(lastEditorRange);
    return true;
  } catch (e) {
    return false;
  }
}

function insertVariable(colName) {
  if (!editorInstance) return;
  
  // Restore cursor position if it was saved
  restoreEditorSelection();
  
  var varHtml = '<span style="background:#f3e8ff;color:#7c3aed;padding:2px 6px;border-radius:4px;font-weight:600;" contenteditable="false">{{' + colName + '}}</span>&nbsp;';
  editorInstance.selection.insertHTML(varHtml);
  showToast('{{' + colName + '}} inséré', 'info');
}

// Edit existing loop in a table
function editTableLoop(tableElement) {
  if (!editorInstance || !tableElement) return;
  
  // Find the loop comment in the table
  var tbody = tableElement.querySelector('tbody');
  if (!tbody) return;
  
  var loopComment = null;
  var currentFilterCol = '';
  var currentFilterVal = '';
  
  // Search for loop comment in tbody
  var isViewLinked = false;
  var isViewSelect = false;
  var isLinkedTable = false;
  var currentViewId = '';
  var currentLinkedTable = '';
  var currentLinkedRefCol = '';
  for (var i = 0; i < tbody.childNodes.length; i++) {
    var node = tbody.childNodes[i];
    if (node.nodeType === 8) { // Comment node
      if (node.textContent === 'LOOP:*') {
        loopComment = node;
        isViewLinked = true;
        break;
      }
      var viewMatch = node.textContent.match(/^LOOP:VIEW:(\d+)$/);
      if (viewMatch) {
        loopComment = node;
        isViewSelect = true;
        currentViewId = viewMatch[1];
        break;
      }
      var tableMatch = node.textContent.match(/^LOOP:TABLE:([^:]+):(.+)$/);
      if (tableMatch) {
        loopComment = node;
        isLinkedTable = true;
        currentLinkedTable = tableMatch[1];
        currentLinkedRefCol = tableMatch[2];
        break;
      }
      var match = node.textContent.match(/^LOOP:([^=]+)=(.*)$/);
      if (match) {
        loopComment = node;
        currentFilterCol = match[1];
        currentFilterVal = match[2];
        break;
      }
    }
  }
  
  if (!loopComment) {
    showToast(currentLang === 'fr' ? 'Aucune boucle trouvée dans ce tableau' : 'No loop found in this table', 'error');
    return;
  }
  
  // For linked table loops, show full editing modal
  if (isLinkedTable) {
    // Build table selector options
    var linkedTableOptions = '<option value="">' + (currentLang === 'fr' ? '-- Choisir une table --' : '-- Choose a table --') + '</option>';
    for (var t = 0; t < allTables.length; t++) {
      if (allTables[t] !== selectedTable) {
        var selectedOpt = allTables[t] === currentLinkedTable ? 'selected' : '';
        linkedTableOptions += '<option value="' + allTables[t] + '" ' + selectedOpt + '>' + allTables[t] + '</option>';
      }
    }
    
    var linkedFormHtml = '<div style="text-align:left;">' +
      '<div style="margin-bottom:15px;">' +
      '<label style="display:block;margin-bottom:5px;font-weight:600;">' + (currentLang === 'fr' ? 'Table liée :' : 'Linked table:') + '</label>' +
      '<select id="edit-linked-table" onchange="updateEditLinkedTableColumns()" style="width:100%;padding:8px;border:1px solid #ccc;border-radius:4px;">' + linkedTableOptions + '</select>' +
      '</div>' +
      '<div style="margin-bottom:15px;">' +
      '<label style="display:block;margin-bottom:5px;font-weight:600;">' + (currentLang === 'fr' ? 'Colonne de référence (vers ' + selectedTable + ') :' : 'Reference column (to ' + selectedTable + '):') + '</label>' +
      '<select id="edit-linked-ref-col" style="width:100%;padding:8px;border:1px solid #ccc;border-radius:4px;">' +
      '<option value="' + currentLinkedRefCol + '" selected>' + currentLinkedRefCol + '</option>' +
      '</select>' +
      '</div>' +
      '</div>';
    
    // Show modal and handle confirmation
    setTimeout(function() {
      // Load columns for the current linked table
      updateEditLinkedTableColumns();
    }, 100);
    
    showModal(currentLang === 'fr' ? '🔗 Modifier le tableau lié' : '🔗 Edit linked table', linkedFormHtml).then(function(confirmed) {
      if (!confirmed) return;
      
      var newLinkedTable = document.getElementById('edit-linked-table').value;
      var newRefCol = document.getElementById('edit-linked-ref-col').value;
      
      if (!newLinkedTable || !newRefCol) {
        showToast(currentLang === 'fr' ? 'Veuillez sélectionner une table et une colonne de référence' : 'Please select a table and reference column', 'error');
        return;
      }
      
      // Update the loop comment
      loopComment.textContent = 'LOOP:TABLE:' + newLinkedTable + ':' + newRefCol;
      
      // Update editor content
      var updatedHtml = tableElement.outerHTML;
      
      showToast(currentLang === 'fr' ? 'Boucle mise à jour' : 'Loop updated', 'success');
    });
    return;
  }
  
  // Build column selector options
  var colOptions = '';
  for (var i = 0; i < tableColumns.length; i++) {
    var selected = tableColumns[i] === currentFilterCol ? 'selected' : '';
    colOptions += '<option value="' + tableColumns[i] + '" ' + selected + '>' + tableColumns[i] + '</option>';
  }
  
  // Build view selector options
  var viewOptions = '<option value="">' + (currentLang === 'fr' ? '-- Choisir une vue --' : '-- Choose a view --') + '</option>';
  for (var v = 0; v < availableViews.length; v++) {
    var viewName = availableViews[v].name;
    var viewId = availableViews[v].id;
    var hasFilters = availableViews[v].filters ? ' 🔍' : '';
    var selectedView = String(viewId) === currentViewId ? 'selected' : '';
    viewOptions += '<option value="' + viewId + '" ' + selectedView + '>' + viewName + hasFilters + '</option>';
  }
  
  // Build value options for current column
  var uniqueVals = getUniqueValuesForColumn(currentFilterCol || tableColumns[0]);
  var valOptions = '<option value="">' + (currentLang === 'fr' ? '-- Choisir une valeur --' : '-- Choose a value --') + '</option>';
  for (var j = 0; j < uniqueVals.length; j++) {
    var selVal = uniqueVals[j] === currentFilterVal ? 'selected' : '';
    valOptions += '<option value="' + uniqueVals[j] + '" ' + selVal + '>' + uniqueVals[j] + '</option>';
  }
  
  // Determine which radio should be checked
  var isFilterChecked = !isViewLinked && !isViewSelect;
  
  var formHtml = '<div style="text-align:left;">' +
    '<div style="margin-bottom:15px;">' +
    '<label style="display:block;margin-bottom:8px;font-weight:600;">' + (currentLang === 'fr' ? 'Type de tableau :' : 'Table type:') + '</label>' +
    '<label style="display:block;margin-bottom:5px;cursor:pointer;">' +
    '<input type="radio" name="edit-loop-type" value="view" ' + (isViewLinked ? 'checked' : '') + ' style="margin-right:8px;">' +
    (currentLang === 'fr' ? 'Lié à la vue courante' : 'Linked to current view') + '</label>' +
    '<label style="display:block;margin-bottom:5px;cursor:pointer;">' +
    '<input type="radio" name="edit-loop-type" value="viewselect" ' + (isViewSelect ? 'checked' : '') + ' style="margin-right:8px;">' +
    (currentLang === 'fr' ? 'Lié à une vue filtrée' : 'Linked to a filtered view') + '</label>' +
    '<label style="display:block;margin-bottom:5px;cursor:pointer;">' +
    '<input type="radio" name="edit-loop-type" value="filter" ' + (isFilterChecked ? 'checked' : '') + ' style="margin-right:8px;">' +
    (currentLang === 'fr' ? 'Avec filtre manuel' : 'With manual filter') + '</label>' +
    '</div>' +
    '<div id="edit-view-select-options" style="' + (isViewSelect ? '' : 'display:none;') + 'border:1px solid #e5e7eb;padding:10px;border-radius:6px;margin-bottom:10px;background:#f0fdf4;">' +
    '<label style="display:block;margin-bottom:5px;font-weight:600;">' + (currentLang === 'fr' ? 'Vue à utiliser :' : 'View to use:') + '</label>' +
    '<select id="edit-loop-view-select" style="width:100%;padding:8px;border:1px solid #ccc;border-radius:4px;">' + viewOptions + '</select>' +
    '</div>' +
    '<div id="edit-filter-options" style="' + (isFilterChecked ? '' : 'display:none;') + 'border:1px solid #e5e7eb;padding:10px;border-radius:6px;background:#f9fafb;">' +
    '<div style="margin-bottom:10px;">' +
    '<label style="display:block;margin-bottom:5px;font-weight:600;">' + (currentLang === 'fr' ? 'Colonne à filtrer :' : 'Column to filter:') + '</label>' +
    '<select id="edit-loop-filter-col" onchange="updateEditLoopValueOptions()" style="width:100%;padding:8px;border:1px solid #ccc;border-radius:4px;">' + colOptions + '</select>' +
    '</div>' +
    '<div style="margin-bottom:10px;">' +
    '<label style="display:block;margin-bottom:5px;font-weight:600;">' + (currentLang === 'fr' ? 'Valeur à rechercher :' : 'Value to search:') + '</label>' +
    '<select id="edit-loop-filter-val-select" style="width:100%;padding:8px;border:1px solid #ccc;border-radius:4px;margin-bottom:5px;">' + valOptions + '</select>' +
    '<input type="text" id="edit-loop-filter-val" value="' + currentFilterVal + '" placeholder="' + (currentLang === 'fr' ? 'Ou saisir manuellement...' : 'Or type manually...') + '" style="width:100%;padding:8px;border:1px solid #ccc;border-radius:4px;box-sizing:border-box;">' +
    '</div>' +
    '</div>' +
    '</div>';
  
  // Add event listeners for radio buttons after modal opens
  setTimeout(function() {
    var radios = document.querySelectorAll('input[name="edit-loop-type"]');
    radios.forEach(function(radio) {
      radio.addEventListener('change', function() {
        var filterOptions = document.getElementById('edit-filter-options');
        var viewSelectOptions = document.getElementById('edit-view-select-options');
        if (filterOptions) {
          filterOptions.style.display = this.value === 'filter' ? 'block' : 'none';
        }
        if (viewSelectOptions) {
          viewSelectOptions.style.display = this.value === 'viewselect' ? 'block' : 'none';
        }
      });
    });
  }, 100);
  
  showModal(currentLang === 'fr' ? '✏️ Modifier la boucle' : '✏️ Edit loop', formHtml).then(function(confirmed) {
    if (!confirmed) return;
    
    var loopType = document.querySelector('input[name="edit-loop-type"]:checked');
    var loopTypeValue = loopType ? loopType.value : 'view';
    
    if (loopTypeValue === 'view') {
      loopComment.textContent = 'LOOP:*';
    } else if (loopTypeValue === 'viewselect') {
      var viewSelect = document.getElementById('edit-loop-view-select');
      var selectedViewId = viewSelect ? viewSelect.value : '';
      if (selectedViewId) {
        loopComment.textContent = 'LOOP:VIEW:' + selectedViewId;
      } else {
        loopComment.textContent = 'LOOP:*';
      }
    } else {
      var newFilterCol = document.getElementById('edit-loop-filter-col').value;
      var newFilterValSelect = document.getElementById('edit-loop-filter-val-select');
      var newFilterValInput = document.getElementById('edit-loop-filter-val');
      var newFilterVal = (newFilterValSelect && newFilterValSelect.value) || (newFilterValInput && newFilterValInput.value) || currentFilterVal;
      loopComment.textContent = 'LOOP:' + newFilterCol + '=' + newFilterVal;
    }
    
    showToast(currentLang === 'fr' ? 'Boucle modifiée !' : 'Loop updated!', 'success');
    scheduleAutoSave();
  });
}

// Remove loop edit button if exists
function removeLoopEditButton() {
  var existing = document.getElementById('loop-edit-btn');
  if (existing) existing.remove();
}

// Show loop edit button near a table
function showLoopEditButton(tableElement, event) {
  removeLoopEditButton();
  
  var btn = document.createElement('button');
  btn.id = 'loop-edit-btn';
  btn.innerHTML = '✏️ ' + (currentLang === 'fr' ? 'Modifier la boucle' : 'Edit loop');
  btn.style.cssText = 'position:absolute;z-index:9999;background:#8b5cf6;color:white;border:none;padding:6px 12px;border-radius:6px;font-size:12px;cursor:pointer;box-shadow:0 2px 8px rgba(0,0,0,0.2);';
  btn.onclick = function(e) {
    e.stopPropagation();
    editTableLoop(tableElement);
    removeLoopEditButton();
  };
  
  // Position near the click
  var editorArea = document.querySelector('.jodit-wysiwyg');
  if (editorArea) {
    var rect = editorArea.getBoundingClientRect();
    btn.style.left = (event.clientX - rect.left + editorArea.scrollLeft) + 'px';
    btn.style.top = (event.clientY - rect.top + editorArea.scrollTop - 40) + 'px';
    editorArea.style.position = 'relative';
    editorArea.appendChild(btn);
    
    // Auto-hide after 5 seconds
    setTimeout(removeLoopEditButton, 5000);
  }
}

// =============================================================================
// JODIT EDITOR
// =============================================================================

function initEditor() {
  editorInstance = Jodit.make('#editor-container', {
    // v2 : Jodit téléchargeait js-beautify et l'éditeur Ace depuis cdnjs.cloudflare.com (mise en forme du HTML, mode
    // « source ») ; il n'en a pas besoin.
    beautifyHTML: false,
    sourceEditor: 'area',
    sourceEditorCDNUrlsJS: [],
    beautifyHTMLCDNUrlsJS: [],
    language: currentLang,
    minHeight: 500,
    placeholder: currentLang === 'fr' ? 'Commencez à écrire votre document ici...' : 'Start writing your document here...',
    allowResizeY: true,
    toolbarAdaptive: false,
    askBeforePasteHTML: false,
    askBeforePasteFromWord: false,
    defaultActionOnPaste: 'insert_clear_html',
    // Allow clicking between tables to insert content
    enter: 'p',
    enterBlock: 'p',
    addNewLine: true,
    addNewLineOnDBLClick: true,
    addNewLineDeltaShow: 20,
    addNewLineTagsTriggers: ['table', 'iframe', 'img', 'hr', 'jodit'],
    controls: {
      insertparagraph: {
        name: 'insertparagraph',
        iconURL: '',
        tooltip: currentLang === 'fr' ? 'Insérer un paragraphe vide (pour espacer les tableaux)' : 'Insert empty paragraph (to space tables)',
        exec: function(editor) {
          // Check if cursor is inside a table
          var current = editor.selection.current();
          var table = null;
          if (current) {
            table = current.closest ? current.closest('table') : null;
            if (!table) {
              var el = current;
              while (el && el.tagName !== 'TABLE') {
                el = el.parentElement;
              }
              table = el;
            }
          }
          
          if (table) {
            // Insert paragraph AFTER the table
            var p = document.createElement('p');
            p.innerHTML = '<br>';
            table.parentNode.insertBefore(p, table.nextSibling);
            // Move cursor to the new paragraph
            editor.selection.setCursorIn(p);
          } else {
            // Not in a table, insert at cursor
            editor.selection.insertHTML('<p><br></p>');
          }
        }
      },
      pagebreak: {
        name: 'pagebreak',
        iconURL: '',
        tooltip: currentLang === 'fr' ? 'Saut de page' : 'Page break',
        exec: function(editor) {
          editor.selection.insertHTML(
            '<div class="page-break-marker" contenteditable="false" style="page-break-after:always;">' +
            '✂ ' + (currentLang === 'fr' ? 'Saut de page' : 'Page break') +
            '</div>'
          );
        }
      },
      tablelayout: {
        name: 'tablelayout',
        iconURL: '',
        tooltip: currentLang === 'fr' ? 'Mise en page (tableaux côte à côte)' : 'Layout (side by side tables)',
        exec: function(editor) {
          var dialog = document.createElement('div');
          dialog.style.cssText = 'position:fixed;top:50%;left:50%;transform:translate(-50%,-50%);background:white;padding:20px;border-radius:8px;box-shadow:0 4px 20px rgba(0,0,0,0.3);z-index:10000;min-width:320px;';
          dialog.innerHTML = '\
            <h3 style="margin:0 0 15px 0;font-size:1.1em;">' + (currentLang === 'fr' ? 'Mise en page avec tableaux' : 'Table Layout') + '</h3>\
            <div style="margin-bottom:15px;">\
              <label style="display:block;margin-bottom:8px;font-weight:500;">' + (currentLang === 'fr' ? 'Type de mise en page' : 'Layout type') + '</label>\
              <select id="layout-type" style="width:100%;padding:8px;border:1px solid #e2e8f0;border-radius:4px;">\
                <option value="2col">' + (currentLang === 'fr' ? '2 colonnes (50% / 50%)' : '2 columns (50% / 50%)') + '</option>\
                <option value="3col">' + (currentLang === 'fr' ? '3 colonnes (33% / 33% / 33%)' : '3 columns (33% / 33% / 33%)') + '</option>\
                <option value="sidebar-left">' + (currentLang === 'fr' ? 'Barre latérale gauche (30% / 70%)' : 'Left sidebar (30% / 70%)') + '</option>\
                <option value="sidebar-right">' + (currentLang === 'fr' ? 'Barre latérale droite (70% / 30%)' : 'Right sidebar (70% / 30%)') + '</option>\
              </select>\
            </div>\
            <div style="background:#f0f9ff;border:1px solid #bae6fd;border-radius:4px;padding:10px;margin-bottom:15px;font-size:12px;">\
              <strong>💡 ' + (currentLang === 'fr' ? 'Astuce' : 'Tip') + ':</strong><br>\
              ' + (currentLang === 'fr' ? 'Vous pouvez insérer un tableau dans chaque cellule pour créer des tableaux côte à côte.' : 'You can insert a table in each cell to create side-by-side tables.') + '\
            </div>\
            <div style="display:flex;gap:10px;">\
              <button id="layout-insert" style="flex:1;padding:10px;background:#3b82f6;color:white;border:none;border-radius:6px;cursor:pointer;">' + (currentLang === 'fr' ? 'Insérer' : 'Insert') + '</button>\
              <button id="layout-cancel" style="flex:1;padding:10px;background:#f1f5f9;border:none;border-radius:6px;cursor:pointer;">' + (currentLang === 'fr' ? 'Annuler' : 'Cancel') + '</button>\
            </div>\
          ';
          
          var overlay = document.createElement('div');
          overlay.style.cssText = 'position:fixed;top:0;left:0;right:0;bottom:0;background:rgba(0,0,0,0.3);z-index:9999;';
          
          document.body.appendChild(overlay);
          document.body.appendChild(dialog);
          
          dialog.querySelector('#layout-insert').addEventListener('click', function() {
            var type = dialog.querySelector('#layout-type').value;
            var html = '';
            var cellStyle = 'border:none;vertical-align:top;padding:10px;';
            
            if (type === '2col') {
              html = '<table style="width:100%;border-collapse:collapse;border:none;"><tr>' +
                '<td style="' + cellStyle + 'width:50%;">' + (currentLang === 'fr' ? '[Colonne 1]' : '[Column 1]') + '</td>' +
                '<td style="' + cellStyle + 'width:50%;">' + (currentLang === 'fr' ? '[Colonne 2]' : '[Column 2]') + '</td>' +
                '</tr></table>';
            } else if (type === '3col') {
              html = '<table style="width:100%;border-collapse:collapse;border:none;"><tr>' +
                '<td style="' + cellStyle + 'width:33%;">' + (currentLang === 'fr' ? '[Colonne 1]' : '[Column 1]') + '</td>' +
                '<td style="' + cellStyle + 'width:34%;">' + (currentLang === 'fr' ? '[Colonne 2]' : '[Column 2]') + '</td>' +
                '<td style="' + cellStyle + 'width:33%;">' + (currentLang === 'fr' ? '[Colonne 3]' : '[Column 3]') + '</td>' +
                '</tr></table>';
            } else if (type === 'sidebar-left') {
              html = '<table style="width:100%;border-collapse:collapse;border:none;"><tr>' +
                '<td style="' + cellStyle + 'width:30%;">' + (currentLang === 'fr' ? '[Barre latérale]' : '[Sidebar]') + '</td>' +
                '<td style="' + cellStyle + 'width:70%;">' + (currentLang === 'fr' ? '[Contenu principal]' : '[Main content]') + '</td>' +
                '</tr></table>';
            } else if (type === 'sidebar-right') {
              html = '<table style="width:100%;border-collapse:collapse;border:none;"><tr>' +
                '<td style="' + cellStyle + 'width:70%;">' + (currentLang === 'fr' ? '[Contenu principal]' : '[Main content]') + '</td>' +
                '<td style="' + cellStyle + 'width:30%;">' + (currentLang === 'fr' ? '[Barre latérale]' : '[Sidebar]') + '</td>' +
                '</tr></table>';
            }
            
            editor.selection.insertHTML(html);
            
            document.body.removeChild(dialog);
            document.body.removeChild(overlay);
          });
          
          dialog.querySelector('#layout-cancel').addEventListener('click', function() {
            document.body.removeChild(dialog);
            document.body.removeChild(overlay);
          });
          
          overlay.addEventListener('click', function() {
            document.body.removeChild(dialog);
            document.body.removeChild(overlay);
          });
        }
      },
      nestedtable: {
        name: 'nestedtable',
        iconURL: '',
        tooltip: currentLang === 'fr' ? 'Insérer un tableau dans la cellule' : 'Insert table in cell',
        exec: function(editor) {
          var selection = editor.selection;
          var current = selection.current();
          var cell = null;
          if (current) {
            cell = current.closest ? current.closest('td, th') : null;
            if (!cell) {
              var el = current;
              while (el && el.tagName !== 'TD' && el.tagName !== 'TH') {
                el = el.parentElement;
              }
              cell = el;
            }
          }
          
          if (!cell) {
            alert(currentLang === 'fr' ? 'Placez le curseur dans une cellule de tableau' : 'Place cursor in a table cell');
            return;
          }
          
          var dialog = document.createElement('div');
          dialog.style.cssText = 'position:fixed;top:50%;left:50%;transform:translate(-50%,-50%);background:white;padding:20px;border-radius:8px;box-shadow:0 4px 20px rgba(0,0,0,0.3);z-index:10000;min-width:280px;';
          dialog.innerHTML = '\
            <h3 style="margin:0 0 15px 0;font-size:1.1em;">' + (currentLang === 'fr' ? 'Tableau imbriqué' : 'Nested Table') + '</h3>\
            <div style="display:grid;grid-template-columns:1fr 1fr;gap:12px;margin-bottom:15px;">\
              <div>\
                <label style="display:block;margin-bottom:4px;font-weight:500;">' + (currentLang === 'fr' ? 'Lignes' : 'Rows') + '</label>\
                <input type="number" id="nested-rows" value="3" min="1" max="20" style="width:100%;padding:8px;border:1px solid #e2e8f0;border-radius:4px;">\
              </div>\
              <div>\
                <label style="display:block;margin-bottom:4px;font-weight:500;">' + (currentLang === 'fr' ? 'Colonnes' : 'Columns') + '</label>\
                <input type="number" id="nested-cols" value="3" min="1" max="10" style="width:100%;padding:8px;border:1px solid #e2e8f0;border-radius:4px;">\
              </div>\
            </div>\
            <div style="margin-bottom:15px;">\
              <label style="display:flex;align-items:center;gap:8px;cursor:pointer;">\
                <input type="checkbox" id="nested-header" checked>\
                ' + (currentLang === 'fr' ? 'Première ligne en en-tête' : 'First row as header') + '\
              </label>\
            </div>\
            <div style="display:flex;gap:10px;">\
              <button id="nested-insert" style="flex:1;padding:10px;background:#3b82f6;color:white;border:none;border-radius:6px;cursor:pointer;">' + (currentLang === 'fr' ? 'Insérer' : 'Insert') + '</button>\
              <button id="nested-cancel" style="flex:1;padding:10px;background:#f1f5f9;border:none;border-radius:6px;cursor:pointer;">' + (currentLang === 'fr' ? 'Annuler' : 'Cancel') + '</button>\
            </div>\
          ';
          
          var overlay = document.createElement('div');
          overlay.style.cssText = 'position:fixed;top:0;left:0;right:0;bottom:0;background:rgba(0,0,0,0.3);z-index:9999;';
          
          document.body.appendChild(overlay);
          document.body.appendChild(dialog);
          
          dialog.querySelector('#nested-insert').addEventListener('click', function() {
            var rows = parseInt(dialog.querySelector('#nested-rows').value) || 3;
            var cols = parseInt(dialog.querySelector('#nested-cols').value) || 3;
            var hasHeader = dialog.querySelector('#nested-header').checked;
            
            var html = '<table style="width:100%;border-collapse:collapse;">';
            for (var r = 0; r < rows; r++) {
              html += '<tr>';
              for (var c = 0; c < cols; c++) {
                var tag = (r === 0 && hasHeader) ? 'th' : 'td';
                var style = 'border:1px solid #000;padding:4px 8px;';
                if (r === 0 && hasHeader) {
                  style += 'background:#f1f5f9;font-weight:bold;';
                }
                html += '<' + tag + ' style="' + style + '"></' + tag + '>';
              }
              html += '</tr>';
            }
            html += '</table>';
            
            editor.selection.insertHTML(html);
            
            document.body.removeChild(dialog);
            document.body.removeChild(overlay);
          });
          
          dialog.querySelector('#nested-cancel').addEventListener('click', function() {
            document.body.removeChild(dialog);
            document.body.removeChild(overlay);
          });
          
          overlay.addEventListener('click', function() {
            document.body.removeChild(dialog);
            document.body.removeChild(overlay);
          });
        }
      },
      columnwidth: {
        name: 'columnwidth',
        iconURL: '',
        tooltip: currentLang === 'fr' ? 'Largeur de la colonne' : 'Column width',
        exec: function(editor) {
          var selection = editor.selection;
          var current = selection.current();
          var cell = null;
          if (current) {
            cell = current.closest ? current.closest('td, th') : null;
            if (!cell) {
              var el = current;
              while (el && el.tagName !== 'TD' && el.tagName !== 'TH') {
                el = el.parentElement;
              }
              cell = el;
            }
          }
          
          if (!cell) {
            alert(currentLang === 'fr' ? 'Placez le curseur dans une cellule' : 'Place cursor in a cell');
            return;
          }
          
          var table = cell.closest('table');
          if (!table) return;
          
          // Get column index
          var colIndex = Array.from(cell.parentElement.children).indexOf(cell);
          
          // Get current width
          var currentWidth = cell.style.width || 'auto';
          var widthValue = parseInt(currentWidth) || 100;
          var widthUnit = currentWidth.includes('%') ? '%' : 'px';
          
          var dialog = document.createElement('div');
          dialog.style.cssText = 'position:fixed;top:50%;left:50%;transform:translate(-50%,-50%);background:white;padding:20px;border-radius:8px;box-shadow:0 4px 20px rgba(0,0,0,0.3);z-index:10000;min-width:280px;';
          dialog.innerHTML = '\
            <h3 style="margin:0 0 15px 0;font-size:1.1em;">' + (currentLang === 'fr' ? 'Largeur de la colonne' : 'Column Width') + '</h3>\
            <div style="margin-bottom:12px;">\
              <label style="display:block;margin-bottom:4px;font-weight:500;">' + (currentLang === 'fr' ? 'Largeur' : 'Width') + '</label>\
              <div style="display:flex;gap:8px;">\
                <input type="number" id="col-width-value" value="' + widthValue + '" min="20" max="1000" style="flex:1;padding:8px;border:1px solid #e2e8f0;border-radius:4px;">\
                <select id="col-width-unit" style="padding:8px;border:1px solid #e2e8f0;border-radius:4px;">\
                  <option value="px" ' + (widthUnit === 'px' ? 'selected' : '') + '>px</option>\
                  <option value="%" ' + (widthUnit === '%' ? 'selected' : '') + '>%</option>\
                </select>\
              </div>\
            </div>\
            <div style="margin-bottom:12px;">\
              <label style="display:flex;align-items:center;gap:8px;cursor:pointer;">\
                <input type="checkbox" id="col-width-all">\
                ' + (currentLang === 'fr' ? 'Appliquer à toute la colonne' : 'Apply to entire column') + '\
              </label>\
            </div>\
            <div style="display:flex;gap:10px;margin-top:15px;">\
              <button id="col-width-apply" style="flex:1;padding:10px;background:#3b82f6;color:white;border:none;border-radius:6px;cursor:pointer;">' + (currentLang === 'fr' ? 'Appliquer' : 'Apply') + '</button>\
              <button id="col-width-cancel" style="flex:1;padding:10px;background:#f1f5f9;border:none;border-radius:6px;cursor:pointer;">' + (currentLang === 'fr' ? 'Annuler' : 'Cancel') + '</button>\
            </div>\
          ';
          
          var overlay = document.createElement('div');
          overlay.style.cssText = 'position:fixed;top:0;left:0;right:0;bottom:0;background:rgba(0,0,0,0.3);z-index:9999;';
          
          document.body.appendChild(overlay);
          document.body.appendChild(dialog);
          
          dialog.querySelector('#col-width-apply').addEventListener('click', function() {
            var value = dialog.querySelector('#col-width-value').value;
            var unit = dialog.querySelector('#col-width-unit').value;
            var applyAll = dialog.querySelector('#col-width-all').checked;
            var widthStyle = value + unit;
            
            if (applyAll) {
              // Apply to all cells in this column
              var rows = table.querySelectorAll('tr');
              rows.forEach(function(row) {
                var cells = row.querySelectorAll('td, th');
                if (cells[colIndex]) {
                  cells[colIndex].style.width = widthStyle;
                }
              });
            } else {
              cell.style.width = widthStyle;
            }
            
            document.body.removeChild(dialog);
            document.body.removeChild(overlay);
          });
          
          dialog.querySelector('#col-width-cancel').addEventListener('click', function() {
            document.body.removeChild(dialog);
            document.body.removeChild(overlay);
          });
          
          overlay.addEventListener('click', function() {
            document.body.removeChild(dialog);
            document.body.removeChild(overlay);
          });
        }
      },
      cellborder: {
        name: 'cellborder',
        iconURL: '',
        tooltip: currentLang === 'fr' ? 'Bordures de la cellule' : 'Cell borders',
        exec: function(editor) {
          var selection = editor.selection;
          var current = selection.current();
          var cell = null;
          if (current) {
            cell = current.closest ? current.closest('td, th') : null;
            if (!cell) {
              var el = current;
              while (el && el.tagName !== 'TD' && el.tagName !== 'TH') {
                el = el.parentElement;
              }
              cell = el;
            }
          }
          
          if (!cell) {
            alert(currentLang === 'fr' ? 'Placez le curseur dans une cellule' : 'Place cursor in a cell');
            return;
          }
          
          // Parse current border style
          var currentBorder = inlineBorderCss(cell) || '1px solid #000';
          var isInvisible = currentBorder.includes('transparent') || currentBorder === 'none' || currentBorder === '';
          var currentColor = '#000000';
          var currentWidth = '1px';
          var currentStyle = 'solid';
          var colorMatch = currentBorder.match(/#[0-9a-fA-F]{6}|#[0-9a-fA-F]{3}|rgb\([^)]+\)/);
          if (colorMatch) currentColor = colorMatch[0];
          var widthMatch = currentBorder.match(/(\d+)px/);
          if (widthMatch) currentWidth = widthMatch[1] + 'px';
          // Detect border style
          if (currentBorder.includes('dashed')) currentStyle = 'dashed';
          else if (currentBorder.includes('dotted')) currentStyle = 'dotted';
          else if (currentBorder.includes('double')) currentStyle = 'double';
          else if (currentBorder.includes('groove')) currentStyle = 'groove';
          else if (currentBorder.includes('ridge')) currentStyle = 'ridge';
          
          var dialog = document.createElement('div');
          dialog.style.cssText = 'position:fixed;top:50%;left:50%;transform:translate(-50%,-50%);background:white;padding:20px;border-radius:8px;box-shadow:0 4px 20px rgba(0,0,0,0.3);z-index:10000;min-width:320px;';
          dialog.innerHTML = '\
            <h3 style="margin:0 0 15px 0;font-size:1.1em;">' + (currentLang === 'fr' ? 'Bordures de la cellule' : 'Cell Borders') + '</h3>\
            <div style="margin-bottom:12px;">\
              <label style="display:flex;align-items:center;gap:8px;cursor:pointer;">\
                <input type="checkbox" id="cell-border-invisible" ' + (isInvisible ? 'checked' : '') + '>\
                ' + (currentLang === 'fr' ? 'Bordures invisibles' : 'Invisible borders') + '\
              </label>\
            </div>\
            <div id="cell-border-options" style="' + (isInvisible ? 'opacity:0.5;pointer-events:none;' : '') + '">\
              <div style="margin-bottom:8px;font-weight:500;">' + (currentLang === 'fr' ? 'Couleur' : 'Color') + '</div>\
              <input type="color" id="cell-border-color" value="' + currentColor + '" style="width:100%;height:36px;border:1px solid #e2e8f0;border-radius:4px;cursor:pointer;">\
              <div style="margin-top:12px;font-weight:500;">' + (currentLang === 'fr' ? 'Type de filet' : 'Line style') + '</div>\
              <select id="cell-border-style" style="width:100%;padding:8px;border:1px solid #e2e8f0;border-radius:4px;">\
                <option value="solid" ' + (currentStyle === 'solid' ? 'selected' : '') + '>' + (currentLang === 'fr' ? '━━━ Plein' : '━━━ Solid') + '</option>\
                <option value="dashed" ' + (currentStyle === 'dashed' ? 'selected' : '') + '>' + (currentLang === 'fr' ? '┅┅┅ Tirets' : '┅┅┅ Dashed') + '</option>\
                <option value="dotted" ' + (currentStyle === 'dotted' ? 'selected' : '') + '>' + (currentLang === 'fr' ? '┈┈┈ Pointillé' : '┈┈┈ Dotted') + '</option>\
                <option value="double" ' + (currentStyle === 'double' ? 'selected' : '') + '>' + (currentLang === 'fr' ? '═══ Double' : '═══ Double') + '</option>\
                <option value="groove" ' + (currentStyle === 'groove' ? 'selected' : '') + '>' + (currentLang === 'fr' ? '▤▤▤ Rainure' : '▤▤▤ Groove') + '</option>\
                <option value="ridge" ' + (currentStyle === 'ridge' ? 'selected' : '') + '>' + (currentLang === 'fr' ? '▥▥▥ Crête' : '▥▥▥ Ridge') + '</option>\
              </select>\
              <div style="margin-top:12px;font-weight:500;">' + (currentLang === 'fr' ? 'Épaisseur' : 'Thickness') + '</div>\
              <select id="cell-border-width" style="width:100%;padding:8px;border:1px solid #e2e8f0;border-radius:4px;">\
                <option value="0.5px" ' + (currentWidth === '0.5px' ? 'selected' : '') + '>0.5px - ' + (currentLang === 'fr' ? 'Très fin' : 'Hairline') + '</option>\
                <option value="0.75px" ' + (currentWidth === '0.75px' ? 'selected' : '') + '>0.75px</option>\
                <option value="1px" ' + (currentWidth === '1px' ? 'selected' : '') + '>1px - ' + (currentLang === 'fr' ? 'Fin' : 'Thin') + '</option>\
                <option value="2px" ' + (currentWidth === '2px' ? 'selected' : '') + '>2px</option>\
                <option value="3px" ' + (currentWidth === '3px' ? 'selected' : '') + '>3px - ' + (currentLang === 'fr' ? 'Moyen' : 'Medium') + '</option>\
                <option value="4px" ' + (currentWidth === '4px' ? 'selected' : '') + '>4px</option>\
                <option value="5px" ' + (currentWidth === '5px' ? 'selected' : '') + '>5px - ' + (currentLang === 'fr' ? 'Épais' : 'Thick') + '</option>\
                <option value="6px" ' + (currentWidth === '6px' ? 'selected' : '') + '>6px</option>\
              </select>\
              <div style="margin-top:12px;font-weight:500;">' + (currentLang === 'fr' ? 'Côtés' : 'Sides') + '</div>\
              <div style="display:grid;grid-template-columns:1fr 1fr;gap:6px;margin-top:4px;">\
                <label style="display:flex;align-items:center;gap:6px;cursor:pointer;"><input type="checkbox" id="cell-border-top" checked> ' + (currentLang === 'fr' ? 'Haut' : 'Top') + '</label>\
                <label style="display:flex;align-items:center;gap:6px;cursor:pointer;"><input type="checkbox" id="cell-border-bottom" checked> ' + (currentLang === 'fr' ? 'Bas' : 'Bottom') + '</label>\
                <label style="display:flex;align-items:center;gap:6px;cursor:pointer;"><input type="checkbox" id="cell-border-left" checked> ' + (currentLang === 'fr' ? 'Gauche' : 'Left') + '</label>\
                <label style="display:flex;align-items:center;gap:6px;cursor:pointer;"><input type="checkbox" id="cell-border-right" checked> ' + (currentLang === 'fr' ? 'Droite' : 'Right') + '</label>\
              </div>\
              <div style="margin-top:12px;padding:10px;background:#f8fafc;border-radius:6px;border:1px solid #e2e8f0;">\
                <div style="font-weight:500;margin-bottom:6px;font-size:0.9em;">' + (currentLang === 'fr' ? 'Aperçu' : 'Preview') + '</div>\
                <div id="cell-border-preview" style="width:100%;height:40px;background:white;border:2px solid #000;"></div>\
              </div>\
            </div>\
            <div style="display:flex;gap:10px;margin-top:15px;">\
              <button id="cell-border-apply" style="flex:1;padding:10px;background:#3b82f6;color:white;border:none;border-radius:6px;cursor:pointer;">' + (currentLang === 'fr' ? 'Appliquer' : 'Apply') + '</button>\
              <button id="cell-border-cancel" style="flex:1;padding:10px;background:#f1f5f9;border:none;border-radius:6px;cursor:pointer;">' + (currentLang === 'fr' ? 'Annuler' : 'Cancel') + '</button>\
            </div>\
          ';
          
          var overlay = document.createElement('div');
          overlay.style.cssText = 'position:fixed;top:0;left:0;right:0;bottom:0;background:rgba(0,0,0,0.3);z-index:9999;';
          
          document.body.appendChild(overlay);
          document.body.appendChild(dialog);
          
          var invisibleCheck = dialog.querySelector('#cell-border-invisible');
          var optionsGroup = dialog.querySelector('#cell-border-options');
          
          invisibleCheck.addEventListener('change', function() {
            optionsGroup.style.opacity = this.checked ? '0.5' : '1';
            optionsGroup.style.pointerEvents = this.checked ? 'none' : 'auto';
          });
          
          // Update preview on change
          function updatePreview() {
            var preview = dialog.querySelector('#cell-border-preview');
            if (preview) {
              var c = dialog.querySelector('#cell-border-color').value;
              var w = dialog.querySelector('#cell-border-width').value;
              var s = dialog.querySelector('#cell-border-style').value;
              preview.style.border = w + ' ' + s + ' ' + c;
            }
          }
          dialog.querySelector('#cell-border-color').addEventListener('input', updatePreview);
          dialog.querySelector('#cell-border-width').addEventListener('change', updatePreview);
          dialog.querySelector('#cell-border-style').addEventListener('change', updatePreview);
          updatePreview();
          
          dialog.querySelector('#cell-border-apply').addEventListener('click', function() {
            var invisible = invisibleCheck.checked;
            var color = dialog.querySelector('#cell-border-color').value;
            var width = dialog.querySelector('#cell-border-width').value;
            var style = dialog.querySelector('#cell-border-style').value;
            var top = dialog.querySelector('#cell-border-top').checked;
            var bottom = dialog.querySelector('#cell-border-bottom').checked;
            var left = dialog.querySelector('#cell-border-left').checked;
            var right = dialog.querySelector('#cell-border-right').checked;
            
            var borderValue = invisible ? 'none' : width + ' ' + style + ' ' + color;
            var noBorder = 'none';
            
            cell.style.borderTop = top ? borderValue : noBorder;
            cell.style.borderBottom = bottom ? borderValue : noBorder;
            cell.style.borderLeft = left ? borderValue : noBorder;
            cell.style.borderRight = right ? borderValue : noBorder;
            notifyEditorChange(editor);
            
            document.body.removeChild(dialog);
            document.body.removeChild(overlay);
          });
          
          dialog.querySelector('#cell-border-cancel').addEventListener('click', function() {
            document.body.removeChild(dialog);
            document.body.removeChild(overlay);
          });
          
          overlay.addEventListener('click', function() {
            document.body.removeChild(dialog);
            document.body.removeChild(overlay);
          });
        }
      },
      tableborder: {
        name: 'tableborder',
        iconURL: '',
        tooltip: currentLang === 'fr' ? 'Bordures du tableau (couleur/invisible)' : 'Table borders (color/invisible)',
        exec: function(editor) {
          var selection = editor.selection;
          var current = selection.current();
          var table = null;
          if (current) {
            table = current.closest ? current.closest('table') : null;
            if (!table) {
              var el = current;
              while (el && el.tagName !== 'TABLE') {
                el = el.parentElement;
              }
              table = el;
            }
          }
          
          if (!table) {
            alert(currentLang === 'fr' ? 'Placez le curseur dans un tableau' : 'Place cursor in a table');
            return;
          }
          
          // Show border options dialog
          var currentBorder = inlineBorderCss(table) || '1px solid #000';
          var isInvisible = currentBorder.includes('transparent') || currentBorder === 'none' || currentBorder === '';
          var currentColor = '#000000';
          var currentWidth = '1px';
          var currentStyle = 'solid';
          var colorMatch = currentBorder.match(/#[0-9a-fA-F]{6}|#[0-9a-fA-F]{3}|rgb\([^)]+\)/);
          if (colorMatch) currentColor = colorMatch[0];
          var widthMatch = currentBorder.match(/(\d+)px/);
          if (widthMatch) currentWidth = widthMatch[1] + 'px';
          if (currentBorder.includes('dashed')) currentStyle = 'dashed';
          else if (currentBorder.includes('dotted')) currentStyle = 'dotted';
          else if (currentBorder.includes('double')) currentStyle = 'double';
          else if (currentBorder.includes('groove')) currentStyle = 'groove';
          else if (currentBorder.includes('ridge')) currentStyle = 'ridge';
          
          var dialog = document.createElement('div');
          dialog.style.cssText = 'position:fixed;top:50%;left:50%;transform:translate(-50%,-50%);background:white;padding:20px;border-radius:8px;box-shadow:0 4px 20px rgba(0,0,0,0.3);z-index:10000;min-width:320px;';
          dialog.innerHTML = `
            <h3 style="margin:0 0 15px 0;font-size:1.1em;">${currentLang === 'fr' ? 'Bordures du tableau' : 'Table Borders'}</h3>
            <div style="margin-bottom:12px;">
              <label style="display:flex;align-items:center;gap:8px;cursor:pointer;">
                <input type="checkbox" id="border-invisible" ${isInvisible ? 'checked' : ''}>
                ${currentLang === 'fr' ? 'Bordures invisibles' : 'Invisible borders'}
              </label>
            </div>
            <div id="border-color-group" style="${isInvisible ? 'opacity:0.5;pointer-events:none;' : ''}">
              <div style="margin-bottom:8px;font-weight:500;">${currentLang === 'fr' ? 'Couleur des bordures' : 'Border color'}</div>
              <input type="color" id="border-color" value="${currentColor}" style="width:100%;height:36px;border:1px solid #e2e8f0;border-radius:4px;cursor:pointer;">
              <div style="margin-top:12px;font-weight:500;">${currentLang === 'fr' ? 'Type de filet' : 'Line style'}</div>
              <select id="border-style" style="width:100%;padding:8px;border:1px solid #e2e8f0;border-radius:4px;">
                <option value="solid" ${currentStyle === 'solid' ? 'selected' : ''}>${currentLang === 'fr' ? '━━━ Plein' : '━━━ Solid'}</option>
                <option value="dashed" ${currentStyle === 'dashed' ? 'selected' : ''}>${currentLang === 'fr' ? '┅┅┅ Tirets' : '┅┅┅ Dashed'}</option>
                <option value="dotted" ${currentStyle === 'dotted' ? 'selected' : ''}>${currentLang === 'fr' ? '┈┈┈ Pointillé' : '┈┈┈ Dotted'}</option>
                <option value="double" ${currentStyle === 'double' ? 'selected' : ''}>${currentLang === 'fr' ? '═══ Double' : '═══ Double'}</option>
                <option value="groove" ${currentStyle === 'groove' ? 'selected' : ''}>${currentLang === 'fr' ? '▤▤▤ Rainure' : '▤▤▤ Groove'}</option>
                <option value="ridge" ${currentStyle === 'ridge' ? 'selected' : ''}>${currentLang === 'fr' ? '▥▥▥ Crête' : '▥▥▥ Ridge'}</option>
              </select>
              <div style="margin-top:12px;font-weight:500;">${currentLang === 'fr' ? 'Épaisseur' : 'Thickness'}</div>
              <select id="border-width" style="width:100%;padding:8px;border:1px solid #e2e8f0;border-radius:4px;">
                <option value="0.5px" ${currentWidth === '0.5px' ? 'selected' : ''}>0.5px - ${currentLang === 'fr' ? 'Très fin' : 'Hairline'}</option>
                <option value="0.75px" ${currentWidth === '0.75px' ? 'selected' : ''}>0.75px</option>
                <option value="1px" ${currentWidth === '1px' ? 'selected' : ''}>1px - ${currentLang === 'fr' ? 'Fin' : 'Thin'}</option>
                <option value="2px" ${currentWidth === '2px' ? 'selected' : ''}>2px</option>
                <option value="3px" ${currentWidth === '3px' ? 'selected' : ''}>3px - ${currentLang === 'fr' ? 'Moyen' : 'Medium'}</option>
                <option value="4px" ${currentWidth === '4px' ? 'selected' : ''}>4px</option>
                <option value="5px" ${currentWidth === '5px' ? 'selected' : ''}>5px - ${currentLang === 'fr' ? 'Épais' : 'Thick'}</option>
                <option value="6px" ${currentWidth === '6px' ? 'selected' : ''}>6px</option>
              </select>
              <div style="margin-top:12px;padding:10px;background:#f8fafc;border-radius:6px;border:1px solid #e2e8f0;">
                <div style="font-weight:500;margin-bottom:6px;font-size:0.9em;">${currentLang === 'fr' ? 'Aperçu' : 'Preview'}</div>
                <div id="border-preview" style="width:100%;height:40px;background:white;border:2px solid #000;"></div>
              </div>
            </div>
            <div style="display:flex;gap:10px;margin-top:15px;">
              <button id="border-apply" style="flex:1;padding:10px;background:#3b82f6;color:white;border:none;border-radius:6px;cursor:pointer;">${currentLang === 'fr' ? 'Appliquer' : 'Apply'}</button>
              <button id="border-cancel" style="flex:1;padding:10px;background:#f1f5f9;border:none;border-radius:6px;cursor:pointer;">${currentLang === 'fr' ? 'Annuler' : 'Cancel'}</button>
            </div>
          `;
          
          var overlay = document.createElement('div');
          overlay.style.cssText = 'position:fixed;top:0;left:0;right:0;bottom:0;background:rgba(0,0,0,0.3);z-index:9999;';
          
          document.body.appendChild(overlay);
          document.body.appendChild(dialog);
          
          var invisibleCheck = dialog.querySelector('#border-invisible');
          var colorGroup = dialog.querySelector('#border-color-group');
          
          invisibleCheck.addEventListener('change', function() {
            colorGroup.style.opacity = this.checked ? '0.5' : '1';
            colorGroup.style.pointerEvents = this.checked ? 'none' : 'auto';
          });
          
          // Update preview on change
          function updateTablePreview() {
            var preview = dialog.querySelector('#border-preview');
            if (preview) {
              var c = dialog.querySelector('#border-color').value;
              var w = dialog.querySelector('#border-width').value;
              var s = dialog.querySelector('#border-style').value;
              preview.style.border = w + ' ' + s + ' ' + c;
            }
          }
          dialog.querySelector('#border-color').addEventListener('input', updateTablePreview);
          dialog.querySelector('#border-width').addEventListener('change', updateTablePreview);
          dialog.querySelector('#border-style').addEventListener('change', updateTablePreview);
          updateTablePreview();
          
          dialog.querySelector('#border-apply').addEventListener('click', function() {
            var invisible = invisibleCheck.checked;
            var color = dialog.querySelector('#border-color').value;
            var width = dialog.querySelector('#border-width').value;
            var style = dialog.querySelector('#border-style').value;
            
            var borderValue = invisible ? 'none' : width + ' ' + style + ' ' + color;
            
            // Apply to table
            table.style.border = borderValue;
            table.style.borderCollapse = 'collapse';
            
            // Apply to all cells
            var cells = table.querySelectorAll('td, th');
            cells.forEach(function(cell) {
              cell.style.border = borderValue;
            });
            notifyEditorChange(editor);
            
            document.body.removeChild(dialog);
            document.body.removeChild(overlay);
          });
          
          dialog.querySelector('#border-cancel').addEventListener('click', function() {
            document.body.removeChild(dialog);
            document.body.removeChild(overlay);
          });
          
          overlay.addEventListener('click', function() {
            document.body.removeChild(dialog);
            document.body.removeChild(overlay);
          });
        }
      },
      verticaltext: {
        name: 'verticaltext',
        iconURL: '',
        tooltip: currentLang === 'fr' ? 'Texte vertical (cliquer pour changer le sens)' : 'Vertical text (click to change direction)',
        exec: function(editor) {
          var selection = editor.selection;
          var current = selection.current();
          if (current) {
            // Find the closest cell (td or th)
            var cell = current.closest ? current.closest('td, th') : null;
            if (!cell) {
              var el = current;
              while (el && el.tagName !== 'TD' && el.tagName !== 'TH') {
                el = el.parentElement;
              }
              cell = el;
            }
            if (cell) {
              // Cycle through: normal -> vertical-rl (bottom to top) -> vertical-lr (top to bottom) -> normal
              var currentMode = cell.style.writingMode;
              if (currentMode === 'vertical-rl') {
                // Switch to vertical-lr (top to bottom, text upright)
                cell.style.writingMode = 'vertical-lr';
                cell.style.textOrientation = 'mixed';
                cell.style.transform = 'rotate(180deg)';
                cell.style.whiteSpace = 'nowrap';
              } else if (currentMode === 'vertical-lr') {
                // Back to normal
                cell.style.writingMode = '';
                cell.style.textOrientation = '';
                cell.style.transform = '';
                cell.style.whiteSpace = '';
              } else {
                // Start with vertical-rl (bottom to top)
                cell.style.writingMode = 'vertical-rl';
                cell.style.textOrientation = 'mixed';
                cell.style.transform = '';
                cell.style.whiteSpace = 'nowrap';
              }
            } else {
              // Not in a table cell, wrap selection in a span
              var html = selection.html;
              if (html) {
                selection.insertHTML('<span style="writing-mode:vertical-rl;text-orientation:mixed;display:inline-block;">' + html + '</span>');
              }
            }
          }
        }
      }
    },
    buttons: [
      'bold', 'italic', 'underline', 'strikethrough', '|',
      'font', 'fontsize', '|',
      'brush', '|',
      'paragraph', '|',
      'ul', 'ol', '|',
      'outdent', 'indent', '|',
      'align', 'verticaltext', '|',
      'table', 'tablelayout', 'nestedtable', '|',
      'tableborder', 'cellborder', 'columnwidth', '|',
      'link', 'image', '|',
      'hr', 'insertparagraph', 'pagebreak', '|',
      'undo', 'redo', '|',
      'eraser', 'source', 'fullsize', 'print'
    ],
    style: {
      'font-family': '"Times New Roman", Times, serif',
      'font-size': '14px',
      'line-height': '1.6'
    },
    iframe: false,
    showCharsCounter: false,
    showWordsCounter: false,
    showXPathInStatusbar: false,
    events: {
      change: function() {
        scheduleAutoSave();
      },
      beforeCommand: function(command) {
        if (editorInstance && VAR_FORMAT_COMMANDS.indexOf(String(command).toLowerCase()) !== -1) unlockVarChips(editorInstance);
      },
      afterCommand: function(command) {
        if (editorInstance && VAR_FORMAT_COMMANDS.indexOf(String(command).toLowerCase()) !== -1) lockVarChips(editorInstance);
      },
      selectionchange: function() {
        // Save cursor position whenever selection changes
        saveEditorSelection();
      },
      blur: function() {
        // Save cursor position when editor loses focus
        saveEditorSelection();
      },
      click: function(e) {
        // Save cursor position on click
        saveEditorSelection();
        // Check if clicked on a table with loop
        var target = e.target;
        var table = target.closest ? target.closest('table') : null;
        if (!table) {
          // Try parent elements
          var el = target;
          while (el && el.tagName !== 'TABLE') {
            el = el.parentElement;
          }
          table = el;
        }
        
        if (table) {
          // Check if this table has a loop comment
          var tbody = table.querySelector('tbody');
          if (tbody) {
            var hasLoop = false;
            for (var i = 0; i < tbody.childNodes.length; i++) {
              var node = tbody.childNodes[i];
              if (node.nodeType === 8 && node.textContent.match(/^LOOP:/)) {
                hasLoop = true;
                break;
              }
            }
            if (hasLoop) {
              showLoopEditButton(table, e);
              return;
            }
          }
        }
        removeLoopEditButton();
      }
    }
  });
  
  // Sticky toolbar disabled - causes issues with variables bar
  // setTimeout(initStickyToolbar, 100);
}

// =============================================================================
// PAGE FORMAT VISUAL
// =============================================================================

function setEditorPageFormat(format) {
  var wrapper = document.getElementById('editor-page-wrapper');
  if (!wrapper) return;
  wrapper.className = '';
  if (format === 'a4') {
    wrapper.className = 'editor-page-a4';
  } else if (format === 'letter') {
    wrapper.className = 'editor-page-letter';
  } else {
    wrapper.className = 'editor-page-free';
  }
  // Sync with PDF page size selector if it exists
  var pdfPageSize = document.getElementById('pdf-page-size');
  if (pdfPageSize && format !== 'free') {
    pdfPageSize.value = format;
  }
}

// =============================================================================
// SAVE / LOAD TEMPLATE
// =============================================================================

function getEditorHtml() {
  if (!editorInstance) return '';
  return editorInstance.value;
}

function setEditorHtml(html) {
  if (!editorInstance) return;
  editorInstance.value = html;
}

// --- Multi-template management ---

var currentTemplateName = '';

// v2 : les modèles sont rangés dans le document, table PUB_Modeles (une ligne de clé « templateIndex »,
// le JSON de tous les modèles ; date et auteur de la dernière modification, l'auteur écrit par Grist lui-même). Les options
// du widget (grist.widgetApi.setOption) ne sont pas gardées par Grist sans « Enregistrer » dans la configuration du widget,
// et le localStorage ne vaut que pour un navigateur : un modèle n'était ni partagé ni conservé.
var T_MODELES = 'PUB_Modeles';
var CLE_MODELES = 'templateIndex';
async function retirerPageAuto(tableId) {
  try {
    var r = await Promise.all([grist.docApi.fetchTable('_grist_Tables'), grist.docApi.fetchTable('_grist_Views_section'), grist.docApi.fetchTable('_grist_Views')]);
    var tb = r[0], vs = r[1], vw = r[2], ref = tb.id[tb.tableId.indexOf(tableId)], vues = [];
    vw.id.forEach(function(vid, i) {
      if (vw.name[i] !== tableId) return;
      var secs = vs.id.filter(function(_, j) { return vs.parentId[j] === vid; });
      if (secs.length && secs.every(function(sid) { return vs.tableRef[vs.id.indexOf(sid)] === ref; })) vues.push(vid);
    });
    if (vues.length) await grist.docApi.applyUserActions([['BulkRemoveRecord', '_grist_Views', vues]]);
  } catch (e) { /* la page reste : sans gravité */ }
}
async function assurerTableModeles() {
  var tables = await grist.docApi.listTables();
  if (tables.indexOf(T_MODELES) !== -1) return;
  await grist.docApi.applyUserActions([['AddTable', T_MODELES, [
    { id: 'Cle', type: 'Text' }, { id: 'Valeur', type: 'Text' }, { id: 'Modifie', type: 'Text' }, { id: 'ModifiePar', type: 'Text' }
  ]]]);
  await grist.docApi.applyUserActions([['ModifyColumn', T_MODELES, 'ModifiePar', { isFormula: false, formula: 'user.Name', recalcWhen: 2, recalcDeps: null }]]);
  await retirerPageAuto(T_MODELES);
}
// La ligne des modèles : { id, valeur } ; null si la table ou la ligne n'existe pas encore
async function lireModelesDuDocument() {
  var tables = await grist.docApi.listTables();
  if (tables.indexOf(T_MODELES) === -1) return null;
  var d = await grist.docApi.fetchTable(T_MODELES);
  var i = (d.Cle || []).indexOf(CLE_MODELES);
  if (i < 0) return null;
  var v = null;
  try { v = JSON.parse(d.Valeur[i] || 'null'); } catch (e) { v = null; }
  return { id: d.id[i], valeur: v };
}

async function getTemplateIndex() {
  // Returns { templates: [ { name: "...", html: "..." }, ... ] }
  try {
    var duDoc = await lireModelesDuDocument();
    if (duDoc && duDoc.valeur && Array.isArray(duDoc.valeur.templates)) return duDoc.valeur;
  } catch (e) {
    console.warn('Error getting templates from the document:', e);
  }
  // Reprise : les modèles d'une version antérieure, rangés dans les options du widget (propres à ce document), sont
  // recopiés dans le document.
  try {
    var idx = await grist.widgetApi.getOption('templateIndex');
    if (idx && Array.isArray(idx.templates) && idx.templates.length) {
      await saveTemplateIndex(idx, true);
      return idx;
    }
  } catch (e) {
    console.warn('Error getting templateIndex from Grist options:', e);
  }
  // Les modèles rangés dans ce navigateur par la v1 : sa clé ne distinguait pas les documents (un modèle pouvait
  // réapparaître dans un autre). Ils ne sont plus lus d'office : on propose, une seule fois par document, de les
  // recopier dans celui-ci.
  var local = null;
  try { local = JSON.parse(localStorage.getItem(TEMPLATE_STORAGE_KEY + 'index') || 'null'); } catch (e) { local = null; }
  if (local && Array.isArray(local.templates) && local.templates.length && !propositionEnCours) {
    var cleProposition = 'grist_doc_template_propose:';
    try { cleProposition += await grist.docApi.getDocName(); } catch (e) { /* nom illisible : une clé commune */ }
    var dejaPropose = false;
    try { dejaPropose = localStorage.getItem(cleProposition) === '1'; } catch (e) { /* stockage refusé */ }
    if (!dejaPropose) {
      propositionEnCours = true;
      try { localStorage.setItem(cleProposition, '1'); } catch (e) { /* stockage refusé */ }
      var noms = local.templates.map(function(tp) { return '« ' + tp.name + ' »'; }).join(', ');
      var oui = confirm(currentLang === 'fr'
        ? local.templates.length + ' modèle(s) trouvé(s) dans ce navigateur, enregistré(s) par la version précédente du widget, peut-être pour un autre document : ' + noms + '.\n\nLes recopier dans CE document, pour que tous ceux qui l\'ouvrent les retrouvent ?'
        : local.templates.length + ' template(s) found in this browser, saved by the previous version of the widget, possibly for another document: ' + noms + '.\n\nCopy them into THIS document, so that everyone who opens it finds them?');
      propositionEnCours = false;
      if (oui) { await saveTemplateIndex(local); return local; }
    }
  }
  return { templates: [] };
}
var propositionEnCours = false;

async function saveTemplateIndex(index, silencieux) {
  try {
    await assurerTableModeles();
    var duDoc = await lireModelesDuDocument();
    var champs = { Valeur: JSON.stringify(index), Modifie: new Date().toISOString() };
    if (duDoc) await grist.docApi.applyUserActions([['UpdateRecord', T_MODELES, duDoc.id, champs]]);
    else { champs.Cle = CLE_MODELES; await grist.docApi.applyUserActions([['AddRecord', T_MODELES, null, champs]]); }
    return true;
  } catch (e) {
    // un lecteur du document ne peut rien enregistrer : on le lui dit
    console.warn('Could not save templates to the document:', e);
    if (!silencieux && typeof showToast === 'function') showToast(currentLang === 'fr' ? 'Modèle non enregistré dans le document (lecture seule ?) : ' + e.message : 'Template not saved in the document (read-only?): ' + e.message, 'error');
    return false;
  }
}

async function refreshTemplateList() {
  var select = document.getElementById('template-list');
  var saveTargetSelect = document.getElementById('save-target-select');
  if (!select) return;
  var index = await getTemplateIndex();
  select.innerHTML = '<option value="">' + t('templateSelectDefault') + '</option>';
  
  // Also update save target dropdown
  if (saveTargetSelect) {
    saveTargetSelect.innerHTML = '<option value="new">' + (currentLang === 'fr' ? '➕ Nouveau modèle' : '➕ New template') + '</option>';
  }
  
  for (var i = 0; i < index.templates.length; i++) {
    var opt = document.createElement('option');
    opt.value = index.templates[i].name;
    opt.textContent = index.templates[i].name;
    if (index.templates[i].name === currentTemplateName) opt.selected = true;
    select.appendChild(opt);
    
    // Add to save target dropdown too
    if (saveTargetSelect) {
      var saveOpt = document.createElement('option');
      saveOpt.value = index.templates[i].name;
      saveOpt.textContent = '📝 ' + index.templates[i].name;
      saveTargetSelect.appendChild(saveOpt);
    }
  }
  // Show/hide delete button
  var delBtn = document.getElementById('btn-delete-template');
  if (delBtn) delBtn.style.display = select.value ? '' : 'none';
}

function onTemplateSelectChange() {
  var select = document.getElementById('template-list');
  var nameInput = document.getElementById('template-name-input');
  var delBtn = document.getElementById('btn-delete-template');
  if (!select) return;
  if (select.value) {
    // Load selected template
    loadTemplateByName(select.value);
    if (nameInput) nameInput.value = select.value;
    if (delBtn) delBtn.style.display = '';
  } else {
    // New template mode — clear editor
    if (nameInput) nameInput.value = '';
    currentTemplateName = '';
    if (delBtn) delBtn.style.display = 'none';
    if (editorInstance) {
      editorInstance.value = '';
      templateHtml = '';
    }
  }
}

async function loadTemplateByName(name) {
  var index = await getTemplateIndex();
  for (var i = 0; i < index.templates.length; i++) {
    if (index.templates[i].name === name) {
      setEditorHtml(index.templates[i].html);
      templateHtml = index.templates[i].html;
      currentTemplateName = name;
      showToast(t('templateLoaded'), 'info');
      return;
    }
  }
}

async function saveTemplate() {
  if (!editorInstance) return;
  templateHtml = getEditorHtml();
  if (!selectedTable) return;

  var nameInput = document.getElementById('template-name-input');
  var saveTargetSelect = document.getElementById('save-target-select');
  var saveTarget = saveTargetSelect ? saveTargetSelect.value : 'new';
  
  var name;
  if (saveTarget === 'new') {
    // Creating new template - use name input
    name = (nameInput ? nameInput.value.trim() : '');
    if (!name) {
      // Prompt for name
      name = prompt(t('templateName'), t('templateNamePlaceholder'));
      if (!name || !name.trim()) return;
      name = name.trim();
    }
  } else {
    // Overwriting existing template
    name = saveTarget;
  }

  var index = await getTemplateIndex();
  // Update existing or add new
  var found = false;
  for (var i = 0; i < index.templates.length; i++) {
    if (index.templates[i].name === name) {
      index.templates[i].html = templateHtml;
      found = true;
      break;
    }
  }
  if (!found) {
    index.templates.push({ name: name, html: templateHtml });
  }

  await saveTemplateIndex(index);
  currentTemplateName = name;
  if (nameInput) nameInput.value = name;
  await refreshTemplateList();
  showToast(saveTarget === 'new' ? t('templateSaved') : (currentLang === 'fr' ? 'Modèle "' + name + '" mis à jour' : 'Template "' + name + '" updated'), 'success');
}

async function loadSavedTemplate() {
  var index = await getTemplateIndex();

  // Legacy migration: try old per-table templates and migrate to global index
  if (index.templates.length === 0 && selectedTable) {
    var legacyHtml = null;
    try {
      legacyHtml = await grist.widgetApi.getOption('template_' + selectedTable);
    } catch (e) {}
    // Also try old per-table index format
    if (!legacyHtml) {
      try {
        var oldIdx = await grist.widgetApi.getOption('templateIndex_' + selectedTable);
        if (oldIdx && Array.isArray(oldIdx.templates) && oldIdx.templates.length > 0) {
          // Migrate all old templates to global index
          index.templates = oldIdx.templates;
          await saveTemplateIndex(index);
        }
      } catch (e) {}
    }
    if (legacyHtml && editorInstance) {
      // Migrate legacy single template
      var legacyName = selectedTable + ' - ' + (currentLang === 'fr' ? 'Modèle importé' : 'Imported template');
      index.templates.push({ name: legacyName, html: legacyHtml });
      await saveTemplateIndex(index);
    }
  }

  if (index.templates.length > 0) {
    // Load the first template by default
    var tpl = index.templates[0];
    setEditorHtml(tpl.html);
    templateHtml = tpl.html;
    currentTemplateName = tpl.name;
    var nameInput = document.getElementById('template-name-input');
    if (nameInput) nameInput.value = tpl.name;
    showToast(t('templateLoaded'), 'info');
  }
  await refreshTemplateList();
}

async function deleteSelectedTemplate() {
  var select = document.getElementById('template-list');
  if (!select || !select.value) return;
  var name = select.value;
  var confirmed = await showModal(t('confirmClearTitle'), t('templateDeleteConfirm').replace('{name}', name));
  if (!confirmed) return;

  var index = await getTemplateIndex();
  index.templates = index.templates.filter(function(tpl) { return tpl.name !== name; });
  await saveTemplateIndex(index);

  currentTemplateName = '';
  var nameInput = document.getElementById('template-name-input');
  if (nameInput) nameInput.value = '';
  editorInstance.value = '';
  templateHtml = '';
  await refreshTemplateList();
  showToast(t('templateDeleted').replace('{name}', name), 'info');
}

async function clearEditor() {
  var confirmed = await showModal(t('confirmClearTitle'), t('confirmClear'));
  if (confirmed && editorInstance) {
    editorInstance.value = '';
    templateHtml = '';
    currentTemplateName = '';
    var nameInput = document.getElementById('template-name-input');
    if (nameInput) nameInput.value = '';
    var select = document.getElementById('template-list');
    if (select) select.value = '';
    var delBtn = document.getElementById('btn-delete-template');
    if (delBtn) delBtn.style.display = 'none';
    
    // Clear saved draft too
    try {
      await grist.widgetApi.setOption('editorDraft', '');
      console.log('Draft cleared');
    } catch (e) {
      console.warn('Could not clear draft:', e);
    }
    
    showToast(t('templateCleared'), 'info');
  }
}

// --- Refresh filters button ---

async function refreshFilters() {
  if (!selectedTable) {
    showToast(currentLang === 'fr' ? 'Sélectionnez d\'abord une table' : 'Select a table first', 'error');
    return;
  }
  
  showToast(currentLang === 'fr' ? 'Actualisation des filtres...' : 'Refreshing filters...', 'info');
  
  // Reload table data
  try {
    var data = await grist.docApi.fetchTable(selectedTable);
    tableData = data;
    
    // Reload views and filters
    await loadViewsForTable(selectedTable);
    
    // Re-render preview
    renderPreview();
    
    showToast(currentLang === 'fr' ? 'Filtres actualisés !' : 'Filters refreshed!', 'success');
  } catch (error) {
    console.error('Error refreshing filters:', error);
    showToast(currentLang === 'fr' ? 'Erreur lors de l\'actualisation' : 'Error refreshing', 'error');
  }
}

// --- PDF template selector ---

async function refreshPdfTemplateList() {
  var select = document.getElementById('pdf-template-select');
  if (!select) return;
  var index = await getTemplateIndex();
  var editorLabel = currentLang === 'fr' ? '-- Modèle actuel de l\'éditeur --' : '-- Current editor template --';
  select.innerHTML = '<option value="">' + editorLabel + '</option>';
  for (var i = 0; i < index.templates.length; i++) {
    var opt = document.createElement('option');
    opt.value = index.templates[i].name;
    opt.textContent = index.templates[i].name;
    select.appendChild(opt);
  }
}

async function onPdfTemplateChange() {
  var select = document.getElementById('pdf-template-select');
  if (!select || !select.value) return;
  // Load selected template into templateHtml for PDF generation
  var index = await getTemplateIndex();
  for (var i = 0; i < index.templates.length; i++) {
    if (index.templates[i].name === select.value) {
      templateHtml = index.templates[i].html;
      return;
    }
  }
}

// =============================================================================
// IMPORT WORD (.docx)
// =============================================================================

// Drag & drop
var dropZone = document.getElementById('drop-zone');
if (dropZone) {
  dropZone.addEventListener('dragover', function(e) {
    e.preventDefault();
    dropZone.classList.add('dragover');
  });
  dropZone.addEventListener('dragleave', function() {
    dropZone.classList.remove('dragover');
  });
  dropZone.addEventListener('drop', function(e) {
    e.preventDefault();
    dropZone.classList.remove('dragover');
    var files = e.dataTransfer.files;
    if (files.length > 0 && files[0].name.endsWith('.docx')) {
      importWord(files[0]);
    }
  });
}

function importWord(file) {
  if (!file) return;
  showToast(currentLang === 'fr' ? 'Import en cours...' : 'Importing...', 'info');
  var reader = new FileReader();
  reader.onload = function(e) {
    var arrayBuffer = e.target.result;
    var options = {
      styleMap: [
        "p[style-name='Title'] => h1:fresh",
        "p[style-name='Titre'] => h1:fresh",
        "p[style-name='Heading 1'] => h1:fresh",
        "p[style-name='Titre 1'] => h1:fresh",
        "p[style-name='Heading 2'] => h2:fresh",
        "p[style-name='Titre 2'] => h2:fresh",
        "p[style-name='Heading 3'] => h3:fresh",
        "p[style-name='Titre 3'] => h3:fresh",
        "p[style-name='Heading 4'] => h4:fresh",
        "p[style-name='Titre 4'] => h4:fresh",
        "p[style-name='List Paragraph'] => li:fresh",
        "p[style-name='Paragraphe de liste'] => li:fresh",
        "p[style-name='Quote'] => blockquote:fresh",
        "p[style-name='Citation'] => blockquote:fresh",
        "p[style-name='Intense Quote'] => blockquote:fresh",
        "p[style-name='Subtitle'] => h2:fresh",
        "p[style-name='Sous-titre'] => h2:fresh",
        "r[style-name='Strong'] => strong",
        "r[style-name='Emphasis'] => em",
        "b => strong",
        "i => em",
        "u => u",
        "strike => s"
      ],
      convertImage: mammoth.images.imgElement(function(image) {
        return image.read('base64').then(function(imageBuffer) {
          return {
            src: 'data:' + image.contentType + ';base64,' + imageBuffer
          };
        });
      }),
      includeDefaultStyleMap: true
    };
    mammoth.convertToHtml({ arrayBuffer: arrayBuffer }, options).then(function(result) {
      var html = result.value;
      if (result.messages.length > 0) {
        console.log('Mammoth messages:', result.messages);
      }
      // Post-process HTML for better layout
      html = postProcessWordHtml(html);
      if (editorInstance) {
        setEditorHtml(html);
        templateHtml = html;
      }
      var warnings = result.messages.filter(function(m) { return m.type === 'warning'; });
      if (warnings.length > 0) {
        showToast(t('importSuccess') + ' (' + warnings.length + ' avertissements)', 'warning');
      } else {
        showToast(t('importSuccess'), 'success');
      }
    }).catch(function(error) {
      console.error('Word import error:', error);
      showToast(t('importError') + error.message, 'error');
    });
  };
  reader.readAsArrayBuffer(file);
}

function postProcessWordHtml(html) {
  // Add max-width to images so they fit in the editor
  html = html.replace(/<img /g, '<img style="max-width:100%;height:auto;" ');

  // Convert page breaks (Mammoth doesn't handle them well)
  // Some Word docs use <br/> for page breaks - we add a visual separator
  html = html.replace(/<br\s*\/?>\s*<br\s*\/?>\s*<br\s*\/?>/g,
    '<hr style="border:none;border-top:2px dashed #cbd5e1;margin:30px 0;page-break-after:always;">');

  // Ensure empty paragraphs have some height (Word uses them for spacing)
  html = html.replace(/<p><\/p>/g, '<p style="min-height:1em;">&nbsp;</p>');

  // Add some spacing to paragraphs
  html = html.replace(/<p>/g, '<p style="margin-bottom:8px;">');

  // Style tables - no visible borders, just padding for layout
  html = html.replace(/<table>/g, '<table style="border-collapse:collapse;width:100%;margin:10px 0;border:none;">');
  html = html.replace(/<td>/g, '<td style="border:none;padding:6px 10px;vertical-align:top;">');
  html = html.replace(/<td /g, '<td style="border:none;padding:6px 10px;vertical-align:top;" ');
  html = html.replace(/<th>/g, '<th style="border:none;padding:6px 10px;font-weight:bold;vertical-align:top;">');
  html = html.replace(/<th /g, '<th style="border:none;padding:6px 10px;font-weight:bold;vertical-align:top;" ');

  return html;
}

// =============================================================================
// PREVIEW (MAIL MERGE)
// =============================================================================

function getRecordCount() {
  if (!tableData || !tableColumns.length) return 0;
  var firstCol = tableColumns[0];
  return (tableData[firstCol] || []).length;
}

function getRecordAt(index) {
  if (!tableData || index < 0) return {};
  var record = {};
  for (var i = 0; i < tableColumns.length; i++) {
    var col = tableColumns[i];
    var arr = tableData[col] || [];
    record[col] = (index < arr.length) ? arr[index] : '';
  }
  return record;
}

// =============================================================================
// LOOP PROCESSING - {{#each Column=Value}}...{{/each}}
// =============================================================================

// Sync bool format between preview and PDF selectors
function syncBoolFormat(value) {
  var pdfSelect = document.getElementById('bool-format');
  var previewSelect = document.getElementById('bool-format-preview');
  if (pdfSelect) pdfSelect.value = value;
  if (previewSelect) previewSelect.value = value;
}

// Resolve {{IMG:column}} or {{IMG:column:width}} in HTML for a specific record
function resolveImagesInHtml(html, record, forPdf) {
  // First, remove the green styling spans around {{IMG:...}}
  html = html.replace(/<span[^>]*style="[^"]*background:#dcfce7[^"]*"[^>]*>(\{\{IMG:[^}]+\}\})<\/span>/g, '$1');
  
  var imgRegex = /\{\{IMG:([^:}]+)(?::(\d+))?\}\}/g;
  return html.replace(imgRegex, function(match, colName, width) {
    var imgValue = record[colName];
    if (!imgValue) {
      return forPdf ? '' : '<span class="var-empty">[IMG: ' + colName + ' vide]</span>';
    }
    
    var imgUrl = resolveImageUrl(imgValue);
    if (!imgUrl) {
      return forPdf ? '' : '<span class="var-empty">[IMG: format non supporté]</span>';
    }
    
    var imgWidth = width ? width + 'px' : 'auto';
    var imgStyle = 'max-width:100%;height:auto;' + (width ? 'width:' + imgWidth + ';' : '');
    return '<img src="' + imgUrl + '" style="' + imgStyle + '" alt="' + colName + '">';
  });
}

// Resolve image URL from various formats
function resolveImageUrl(value) {
  if (!value) return null;
  
  var str = String(value).trim();
  
  // 1. Already a web URL (http:// or https://)
  if (str.startsWith('http://') || str.startsWith('https://')) {
    return str;
  }
  
  // 2. Grist Attachment format - array of attachment objects [{id: 123, ...}]
  if (Array.isArray(value) && value.length > 0 && value[0].id) {
    // Build Grist attachment URL
    var attachmentId = value[0].id;
    if (gristServerUrl && gristDocId) {
      return gristServerUrl + '/api/docs/' + gristDocId + '/attachments/' + attachmentId + '/download';
    }
    return null;
  }
  
  // 3. Grist Attachment ID (just a number)
  if (/^\d+$/.test(str)) {
    if (gristServerUrl && gristDocId) {
      return gristServerUrl + '/api/docs/' + gristDocId + '/attachments/' + str + '/download';
    }
    return null;
  }
  
  // 4. Data URL (base64 encoded image)
  if (str.startsWith('data:image/')) {
    return str;
  }
  
  // 5. Relative path with configured base URL
  var imageBaseUrl = document.getElementById('image-base-url')?.value;
  if (imageBaseUrl) {
    // Remove trailing slash from base URL
    imageBaseUrl = imageBaseUrl.replace(/\/+$/, '');
    // Remove leading slash from path
    var path = str.replace(/^\/+/, '');
    return imageBaseUrl + '/' + path;
  }
  
  // 6. Try as-is (might be a relative URL that works)
  return str;
}

function formatValueForDisplay(value) {
  if (value === null || value === undefined || value === '') return '';
  
  // Handle booleans - convert to readable format or checkbox
  // Check both selectors (preview and PDF tab)
  var boolFormatSelect = document.getElementById('bool-format') || document.getElementById('bool-format-preview');
  var useCheckbox = boolFormatSelect && boolFormatSelect.value === 'checkbox';
  
  if (value === true || value === 'true') {
    return useCheckbox ? '☑' : (currentLang === 'fr' ? 'Oui' : 'Yes');
  }
  if (value === false || value === 'false') {
    return useCheckbox ? '☐' : (currentLang === 'fr' ? 'Non' : 'No');
  }
  
  var str = String(value);
  
  // Check if it's a Grist timestamp (number of seconds since epoch, typically 10+ digits)
  if (/^\d{10,}$/.test(str)) {
    var timestamp = parseInt(str);
    var date = new Date(timestamp * 1000);
    if (!isNaN(date.getTime())) {
      var day = String(date.getDate()).padStart(2, '0');
      var month = String(date.getMonth() + 1).padStart(2, '0');
      var year = date.getFullYear();
      return day + '/' + month + '/' + year;
    }
  }
  
  // Check if it's an ISO date format (YYYY-MM-DD) and convert to French format (DD/MM/YYYY)
  var isoDateMatch = str.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (isoDateMatch) {
    var year = isoDateMatch[1];
    var month = isoDateMatch[2];
    var day = isoDateMatch[3];
    return day + '/' + month + '/' + year;
  }
  
  return str;
}

function normalizeForComparison(value) {
  if (!value) return '';
  var str = String(value).trim().toLowerCase();
  
  // Handle Grist timestamp (number of seconds since epoch)
  if (/^\d{10,}$/.test(str)) {
    var date = new Date(parseInt(str) * 1000);
    if (!isNaN(date.getTime())) {
      // Return multiple formats for matching
      var day = String(date.getDate()).padStart(2, '0');
      var month = String(date.getMonth() + 1).padStart(2, '0');
      var year = date.getFullYear();
      var shortYear = String(year).slice(-2);
      return day + '/' + month + '/' + year + '|' + day + '/' + month + '/' + shortYear + '|' + year + '-' + month + '-' + day;
    }
  }
  
  // Handle ISO date format (2026-02-16)
  var isoMatch = str.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (isoMatch) {
    var y = isoMatch[1], m = isoMatch[2], d = isoMatch[3];
    return d + '/' + m + '/' + y + '|' + d + '/' + m + '/' + y.slice(-2) + '|' + y + '-' + m + '-' + d;
  }
  
  // Handle French date format (16/02/2026 or 16/02/26)
  var frMatch = str.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})/);
  if (frMatch) {
    var dd = frMatch[1].padStart(2, '0');
    var mm = frMatch[2].padStart(2, '0');
    var yy = frMatch[3];
    if (yy.length === 2) {
      yy = (parseInt(yy) > 50 ? '19' : '20') + yy;
    }
    return dd + '/' + mm + '/' + yy + '|' + dd + '/' + mm + '/' + yy.slice(-2) + '|' + yy + '-' + mm + '-' + dd;
  }
  
  return str;
}

function processLoops(html, forPdf) {
  if (!tableData || !tableColumns.length) return html;
  
  var resolved = html;
  
  // Process HTML comment-based loops (for tables): <!--LOOP:Column=Value-->...<!--/LOOP-->
  // Also supports <!--LOOP:*--> for view-linked tables (all rows)
  // Also supports <!--LOOP:VIEW:viewId--> for specific view filters
  // Also supports <!--LOOP:TABLE:tableName:refColumn--> for linked tables
  var commentLoopRegex = /<!--LOOP:(\*|VIEW:\d+|TABLE:[^:]+:[^-]+|[^=]+=[^-]+)-->([\s\S]*?)<!--\/LOOP-->/gi;
  resolved = resolved.replace(commentLoopRegex, function(match, loopSpec, loopContent) {
    if (loopSpec === '*') {
      // View-linked: show all rows from current view
      return executeLoopAllRows(loopContent, forPdf);
    } else if (loopSpec.startsWith('VIEW:')) {
      // View-select: show rows filtered by specific view
      var viewId = loopSpec.substring(5);
      return executeLoopFromView(viewId, loopContent, forPdf);
    } else if (loopSpec.startsWith('TABLE:')) {
      // Linked table: TABLE:tableName:refColumn
      var tableParts = loopSpec.substring(6).split(':');
      var linkedTableName = tableParts[0].trim();
      var refColumn = tableParts[1].trim();
      return executeLoopLinkedTable(linkedTableName, refColumn, loopContent, forPdf);
    } else {
      // Filtered: parse Column=Value
      var parts = loopSpec.split('=');
      var filterCol = parts[0].trim();
      var filterVal = parts.slice(1).join('=').trim(); // Handle values with = in them
      return executeLoop(filterCol, filterVal, loopContent, forPdf);
    }
  });
  
  // Special case: handle loops inside table rows
  // Pattern: <tr>...<td>{{#each...}}</td>...</tr>...<tr>...</tr>...<tr>...<td>{{/each}}</td>...</tr>
  // This happens when Jodit puts the loop markers in table cells
  var tableLoopRegex = /<tr[^>]*>([^]*?)<td[^>]*>([^<]*\{\{#each\s+([^=}]+)=([^}]+)\}\}[^<]*)<\/td>([^]*?)<\/tr>([^]*?)<tr[^>]*>([^]*?)<\/tr>([^]*?)<tr[^>]*>([^]*?)<td[^>]*>([^<]*\{\{\/each\}\}[^<]*)<\/td>([^]*?)<\/tr>/gi;
  
  resolved = resolved.replace(tableLoopRegex, function(match, before1, eachCell, filterCol, filterVal, after1, between, rowContent, after2, before3, endCell, after3) {
    // Extract the template row (the middle <tr>)
    var templateRow = '<tr>' + rowContent + '</tr>';
    var result = executeLoop(filterCol.trim(), filterVal.trim(), templateRow, forPdf);
    return result;
  });
  
  // Simpler table loop: <tr> containing {{#each}} ... next <tr> with content ... <tr> with {{/each}}
  // Try to detect: row with #each, then row(s) with variables, then row with /each
  var simpleTableLoopRegex = /<tr[^>]*>\s*<td[^>]*>\s*\{\{#each\s+([^=}]+)=([^}]+)\}\}\s*<\/td>\s*<\/tr>\s*(<tr[^>]*>[\s\S]*?<\/tr>)\s*<tr[^>]*>\s*<td[^>]*>\s*\{\{\/each\}\}\s*<\/td>\s*<\/tr>/gi;
  
  resolved = resolved.replace(simpleTableLoopRegex, function(match, filterCol, filterVal, templateRows) {
    return executeLoop(filterCol.trim(), filterVal.trim(), templateRows, forPdf);
  });
  
  // Regex to match {{#each Column=Value}}...{{/each}}
  // Supports both plain text and styled spans
  var loopRegex = /\{\{#each\s+([^=}]+)=([^}]+)\}\}([\s\S]*?)\{\{\/each\}\}/g;
  var styledLoopRegex = /<span[^>]*>\{\{#each\s+([^=}]+)=([^}]+)\}\}<\/span>([\s\S]*?)<span[^>]*>\{\{\/each\}\}<\/span>/g;
  
  // Process styled loops first
  resolved = resolved.replace(styledLoopRegex, function(match, filterCol, filterVal, loopContent) {
    return executeLoop(filterCol.trim(), filterVal.trim(), loopContent, forPdf);
  });
  
  // Process plain text loops
  resolved = resolved.replace(loopRegex, function(match, filterCol, filterVal, loopContent) {
    return executeLoop(filterCol.trim(), filterVal.trim(), loopContent, forPdf);
  });
  
  return resolved;
}

function executeLoopFromView(viewId, loopContent, forPdf) {
  // Execute loop using filters from a specific view
  if (!tableData || !tableColumns.length) return '';
  
  // Find the view in availableViews
  var viewInfo = null;
  for (var i = 0; i < availableViews.length; i++) {
    if (String(availableViews[i].id) === String(viewId)) {
      viewInfo = availableViews[i];
      break;
    }
  }
  
  if (!viewInfo) {
    return '<span style="color:red;">[' + (currentLang === 'fr' ? 'Vue non trouvée: ' : 'View not found: ') + viewId + ']</span>';
  }
  
  // Parse filters from the view
  // viewInfo.filters is now an array of {colRef, filter} objects from _grist_Filters
  var filters = [];
  if (viewInfo.filters && Array.isArray(viewInfo.filters)) {
    try {
      for (var f = 0; f < viewInfo.filters.length; f++) {
        var filterDef = viewInfo.filters[f];
        var colRef = filterDef.colRef;
        var filterJson = filterDef.filter;
        
        // Resolve column name from colRef
        var colName = columnIdToName[colRef];
        if (colName && filterJson) {
          // Parse filter values: {"included":[...]} or {"excluded":[...]}
          var filterData = JSON.parse(filterJson);
          if (filterData.included && filterData.included.length > 0) {
            filters.push({
              column: colName,
              type: 'included',
              values: filterData.included
            });
          } else if (filterData.excluded && filterData.excluded.length > 0) {
            filters.push({
              column: colName,
              type: 'excluded',
              values: filterData.excluded
            });
          }
        }
      }
    } catch (e) {
      console.error('Error parsing view filters:', e);
    }
  }
  
  console.log('Executing loop from view', viewInfo.name, 'with filters:', filters);
  
  // Get the number of rows
  var firstCol = tableColumns[0];
  var rowCount = tableData[firstCol] ? tableData[firstCol].length : 0;
  
  if (rowCount === 0) {
    return '<span style="color:#f59e0b;font-style:italic;">[' + (currentLang === 'fr' ? 'Aucune ligne' : 'No rows') + ']</span>';
  }
  
  // Generate output for each row that matches the filters
  var output = '';
  var matchCount = 0;
  
  for (var j = 0; j < rowCount; j++) {
    var rowRecord = getRecordAt(j);
    
    // Check if row matches all filters
    var matches = true;
    for (var fi = 0; fi < filters.length; fi++) {
      var filter = filters[fi];
      var rowVal = rowRecord[filter.column];
      
      // Check if row value matches the filter
      var found = false;
      for (var vi = 0; vi < filter.values.length; vi++) {
        // Compare as same type (number to number, string to string)
        if (rowVal === filter.values[vi] || String(rowVal) === String(filter.values[vi])) {
          found = true;
          break;
        }
      }
      
      if (filter.type === 'included') {
        // For included filters, row must have one of the values
        if (!found) {
          matches = false;
          break;
        }
      } else if (filter.type === 'excluded') {
        // For excluded filters, row must NOT have any of the values
        if (found) {
          matches = false;
          break;
        }
      }
    }
    
    if (!matches) continue;
    matchCount++;
    
    // Resolve variables in loopContent for this row
    var rowHtml = loopContent;
    for (var col in rowRecord) {
      var val = rowRecord[col];
      var display = formatValueForDisplay(val);
      
      // Replace styled spans
      var styledRegex = varChipRegex(col);
      if (display) {
        if (forPdf) {
          rowHtml = rowHtml.replace(styledRegex, sanitize(display));
        } else {
          rowHtml = rowHtml.replace(styledRegex, '<span class="var-resolved">' + sanitize(display) + '</span>');
        }
      } else {
        rowHtml = rowHtml.replace(styledRegex, '');
      }
      
      // Replace plain text variables
      var plainRegex = new RegExp('\\{\\{' + escapeRegex(col) + '\\}\\}', 'g');
      if (display) {
        if (forPdf) {
          rowHtml = rowHtml.replace(plainRegex, sanitize(display));
        } else {
          rowHtml = rowHtml.replace(plainRegex, '<span class="var-resolved">' + sanitize(display) + '</span>');
        }
      } else {
        rowHtml = rowHtml.replace(plainRegex, '');
      }
    }
    // Resolve images for this row
    rowHtml = resolveImagesInHtml(rowHtml, rowRecord, forPdf);
    output += rowHtml;
  }
  
  if (matchCount === 0) {
    return '<span style="color:#f59e0b;font-style:italic;">[' + (currentLang === 'fr' ? 'Aucune ligne correspondante dans la vue ' : 'No matching rows in view ') + viewInfo.name + ']</span>';
  }
  
  return output;
}

// Cache for linked table data
var linkedTableCache = {};

async function executeLoopLinkedTableAsync(linkedTableName, refColumn, loopContent, forPdf, currentRecordId) {
  // Execute loop for rows from a linked table, filtered by reference to current record
  // Example: Facture_details where Facture_Ref = currentRecordId
  
  var output = '';
  
  try {
    // Fetch linked table data (use cache if available)
    var linkedData;
    if (linkedTableCache[linkedTableName]) {
      linkedData = linkedTableCache[linkedTableName];
    } else {
      linkedData = await grist.docApi.fetchTable(linkedTableName);
      linkedTableCache[linkedTableName] = linkedData;
    }
    
    if (!linkedData || !linkedData.id) {
      return '<span style="color:#ef4444;font-style:italic;">[' + (currentLang === 'fr' ? 'Table non trouvée: ' : 'Table not found: ') + linkedTableName + ']</span>';
    }
    
    // Check if refColumn exists
    if (!linkedData[refColumn]) {
      return '<span style="color:#ef4444;font-style:italic;">[' + (currentLang === 'fr' ? 'Colonne de référence non trouvée: ' : 'Reference column not found: ') + refColumn + ']</span>';
    }
    
    var rowCount = linkedData.id.length;
    var matchCount = 0;
    
    // Get columns from linked table
    var linkedColumns = Object.keys(linkedData).filter(function(k) {
      return k !== 'id' && k !== 'manualSort' && !k.startsWith('gristHelper_');
    });
    
    for (var i = 0; i < rowCount; i++) {
      // Check if this row references the current record
      var refValue = linkedData[refColumn][i];
      
      // Handle both direct ID and reference object
      var refId = refValue;
      if (typeof refValue === 'object' && refValue !== null) {
        refId = refValue.id || refValue;
      }
      
      if (refId !== currentRecordId) continue;
      
      matchCount++;
      
      // Build row record
      var rowRecord = { id: linkedData.id[i] };
      for (var c = 0; c < linkedColumns.length; c++) {
        var col = linkedColumns[c];
        rowRecord[col] = linkedData[col][i];
      }
      
      // Resolve variables in loopContent for this row
      var rowHtml = loopContent;
      for (var col in rowRecord) {
        if (col === 'id') continue;
        var val = rowRecord[col];
        var display = formatValueForDisplay(val);
        
        // Replace styled spans
        var styledRegex = varChipRegex(col);
        if (display) {
          if (forPdf) {
            rowHtml = rowHtml.replace(styledRegex, sanitize(display));
          } else {
            rowHtml = rowHtml.replace(styledRegex, '<span class="var-resolved">' + sanitize(display) + '</span>');
          }
        } else {
          rowHtml = rowHtml.replace(styledRegex, '');
        }
        
        // Replace plain text variables
        var plainRegex = new RegExp('\\{\\{' + escapeRegex(col) + '\\}\\}', 'g');
        if (display) {
          if (forPdf) {
            rowHtml = rowHtml.replace(plainRegex, sanitize(display));
          } else {
            rowHtml = rowHtml.replace(plainRegex, '<span class="var-resolved">' + sanitize(display) + '</span>');
          }
        } else {
          rowHtml = rowHtml.replace(plainRegex, '');
        }
      }
      // Resolve images for this row
      rowHtml = resolveImagesInHtml(rowHtml, rowRecord, forPdf);
      output += rowHtml;
    }
    
    if (matchCount === 0) {
      return '<span style="color:#f59e0b;font-style:italic;">[' + (currentLang === 'fr' ? 'Aucune ligne liée dans ' : 'No linked rows in ') + linkedTableName + ']</span>';
    }
    
    return output;
  } catch (error) {
    console.error('Error in executeLoopLinkedTableAsync:', error);
    return '<span style="color:#ef4444;font-style:italic;">[' + (currentLang === 'fr' ? 'Erreur: ' : 'Error: ') + error.message + ']</span>';
  }
}

function executeLoopLinkedTable(linkedTableName, refColumn, loopContent, forPdf) {
  // Synchronous wrapper - returns placeholder that will be replaced async
  // For PDF, we need to wait for data - this is handled by processLoopsAsync
  // Get current record ID
  if (!tableData || !tableData.id || tableData.id.length === 0) {
    return '<span style="color:#ef4444;font-style:italic;">[' + (currentLang === 'fr' ? 'Pas d\'enregistrement courant' : 'No current record') + ']</span>';
  }
  
  var currentRecordId = tableData.id[currentRecordIndex];
  
  // Create a unique placeholder
  var placeholderId = 'linked-table-' + linkedTableName + '-' + refColumn + '-' + currentRecordId + '-' + Date.now();
  
  // Execute async and update DOM when ready
  executeLoopLinkedTableAsync(linkedTableName, refColumn, loopContent, forPdf, currentRecordId).then(function(result) {
    var placeholder = document.getElementById(placeholderId);
    if (placeholder) {
      // Create a temporary container to parse the result
      var temp = document.createElement('tbody');
      temp.innerHTML = result;
      // Replace placeholder's parent row or the placeholder itself
      var parentTr = placeholder.closest('tr');
      if (parentTr && parentTr.parentNode) {
        // Replace the placeholder row with the new rows
        var parent = parentTr.parentNode;
        while (temp.firstChild) {
          parent.insertBefore(temp.firstChild, parentTr);
        }
        parent.removeChild(parentTr);
      } else {
        // Fallback: just replace the span
        placeholder.outerHTML = result;
      }
    }
  });
  
  // Return a placeholder row instead of a span
  return '<tr id="' + placeholderId + '"><td colspan="99" style="color:#6b7280;font-style:italic;text-align:center;">' + (currentLang === 'fr' ? 'Chargement...' : 'Loading...') + '</td></tr>';
}

// Async version of processLoops for PDF generation - waits for linked table data
async function processLoopsAsync(html, forPdf) {
  if (!tableData || !tableColumns.length) return html;
  
  var resolved = html;
  
  // Process HTML comment-based loops (for tables): <!--LOOP:Column=Value-->...<!--/LOOP-->
  // Handle TABLE: loops specially - they need async processing
  var commentLoopRegex = /<!--LOOP:(\*|VIEW:\d+|TABLE:[^:]+:[^-]+|[^=]+=[^-]+)-->([\s\S]*?)<!--\/LOOP-->/gi;
  
  // Collect all matches first
  var matches = [];
  var match;
  var tempHtml = resolved;
  var regex = new RegExp(commentLoopRegex.source, 'gi');
  while ((match = regex.exec(tempHtml)) !== null) {
    matches.push({
      fullMatch: match[0],
      loopSpec: match[1],
      loopContent: match[2],
      index: match.index
    });
  }
  
  // Process matches in reverse order to preserve indices
  for (var i = matches.length - 1; i >= 0; i--) {
    var m = matches[i];
    var replacement;
    
    if (m.loopSpec === '*') {
      replacement = executeLoopAllRows(m.loopContent, forPdf);
    } else if (m.loopSpec.startsWith('VIEW:')) {
      var viewId = m.loopSpec.substring(5);
      replacement = executeLoopFromView(viewId, m.loopContent, forPdf);
    } else if (m.loopSpec.startsWith('TABLE:')) {
      // Linked table: TABLE:tableName:refColumn - AWAIT the async function
      var tableParts = m.loopSpec.substring(6).split(':');
      var linkedTableName = tableParts[0].trim();
      var refColumn = tableParts[1].trim();
      
      // Get current record ID
      var currentRecordId = tableData.id[currentRecordIndex];
      // Await the async function directly for PDF
      replacement = await executeLoopLinkedTableAsync(linkedTableName, refColumn, m.loopContent, forPdf, currentRecordId);
    } else {
      // Filtered: parse Column=Value
      var parts = m.loopSpec.split('=');
      var filterCol = parts[0].trim();
      var filterVal = parts.slice(1).join('=').trim();
      replacement = executeLoop(filterCol, filterVal, m.loopContent, forPdf);
    }
    
    resolved = resolved.substring(0, m.index) + replacement + resolved.substring(m.index + m.fullMatch.length);
  }
  
  // Process other loop types (same as sync version)
  // Special case: handle loops inside table rows
  var tableLoopRegex = /<tr[^>]*>([^]*?)<td[^>]*>([^<]*\{\{#each\s+([^=}]+)=([^}]+)\}\}[^<]*)<\/td>([^]*?)<\/tr>([^]*?)<tr[^>]*>([^]*?)<\/tr>([^]*?)<tr[^>]*>([^]*?)<td[^>]*>([^<]*\{\{\/each\}\}[^<]*)<\/td>([^]*?)<\/tr>/gi;
  
  resolved = resolved.replace(tableLoopRegex, function(match, before1, eachCell, filterCol, filterVal, after1, between, rowContent, after2, before3, endCell, after3) {
    var templateRow = '<tr>' + rowContent + '</tr>';
    var result = executeLoop(filterCol.trim(), filterVal.trim(), templateRow, forPdf);
    return result;
  });
  
  // Simpler table loop
  var simpleTableLoopRegex = /<tr[^>]*>\s*<td[^>]*>\s*\{\{#each\s+([^=}]+)=([^}]+)\}\}\s*<\/td>\s*<\/tr>\s*(<tr[^>]*>[\s\S]*?<\/tr>)\s*<tr[^>]*>\s*<td[^>]*>\s*\{\{\/each\}\}\s*<\/td>\s*<\/tr>/gi;
  
  resolved = resolved.replace(simpleTableLoopRegex, function(match, filterCol, filterVal, templateRows) {
    return executeLoop(filterCol.trim(), filterVal.trim(), templateRows, forPdf);
  });
  
  // Regex to match {{#each Column=Value}}...{{/each}}
  var loopRegex = /\{\{#each\s+([^=}]+)=([^}]+)\}\}([\s\S]*?)\{\{\/each\}\}/g;
  var styledLoopRegex = /<span[^>]*>\{\{#each\s+([^=}]+)=([^}]+)\}\}<\/span>([\s\S]*?)<span[^>]*>\{\{\/each\}\}<\/span>/g;
  
  resolved = resolved.replace(styledLoopRegex, function(match, filterCol, filterVal, loopContent) {
    return executeLoop(filterCol.trim(), filterVal.trim(), loopContent, forPdf);
  });
  
  resolved = resolved.replace(loopRegex, function(match, filterCol, filterVal, loopContent) {
    return executeLoop(filterCol.trim(), filterVal.trim(), loopContent, forPdf);
  });
  
  return resolved;
}

// Async version of resolveTemplate for PDF generation
async function resolveTemplateAsync(html, record, forPdf) {
  var resolved = unwrapVarChips(html);
  
  // Process loops with async support for linked tables
  resolved = await processLoopsAsync(resolved, forPdf);
  
  for (var col in record) {
    var val = record[col];
    var display = formatValueForDisplay(val);
    var styledRegex = varChipRegex(col);
    if (display) {
      if (forPdf) {
        resolved = resolved.replace(styledRegex, sanitize(display));
      } else {
        resolved = resolved.replace(styledRegex, '<span class="var-resolved">' + sanitize(display) + '</span>');
      }
    } else {
      if (forPdf) {
        resolved = resolved.replace(styledRegex, '<em>[' + col + ']</em>');
      } else {
        resolved = resolved.replace(styledRegex, '<span class="var-empty">[' + col + ': vide]</span>');
      }
    }
    var plainRegex = new RegExp('\\{\\{' + escapeRegex(col) + '\\}\\}', 'g');
    if (display) {
      if (forPdf) {
        resolved = resolved.replace(plainRegex, sanitize(display));
      } else {
        resolved = resolved.replace(plainRegex, '<span class="var-resolved">' + sanitize(display) + '</span>');
      }
    } else {
      if (forPdf) {
        resolved = resolved.replace(plainRegex, '<em>[' + col + ']</em>');
      } else {
        resolved = resolved.replace(plainRegex, '<span class="var-empty">[' + col + ': vide]</span>');
      }
    }
  }
  
  if (forPdf) {
    resolved = resolved.replace(/<div[^>]*class="page-break-marker"[^>]*>[\s\S]*?<\/div>/g, '<div style="page-break-after:always;"></div>');
    resolved = resolved.replace(/background-color:\s*rgb\(243,\s*232,\s*255\);?/g, '');
    resolved = resolved.replace(/background-color:\s*#f3e8ff;?/g, '');
    resolved = resolved.replace(/color:\s*rgb\(124,\s*58,\s*237\);?/g, '');
    resolved = resolved.replace(/color:\s*#7c3aed;?/g, '');
    resolved = resolved.replace(/<table(?![^>]*style=)/g, '<table style="border-collapse:collapse;"');
  }
  return resolved;
}

function executeLoopAllRows(loopContent, forPdf) {
  // Execute loop for rows from "Select By" filtered view
  // If no filtered records, fall back to all tableData rows
  
  var recordsToUse = filteredRecords.length > 0 ? filteredRecords : null;
  
  // If we have filtered records from "Select By", use them
  if (recordsToUse && recordsToUse.length > 0) {
    console.log('Using filtered records from Select By:', recordsToUse.length);
    var output = '';
    for (var j = 0; j < recordsToUse.length; j++) {
      var rowRecord = recordsToUse[j];
      
      // Resolve variables in loopContent for this row
      var rowHtml = loopContent;
      for (var col in rowRecord) {
        if (col === 'id') continue;
        var val = rowRecord[col];
        var display = formatValueForDisplay(val);
        
        // Replace styled spans
        var styledRegex = varChipRegex(col);
        if (display) {
          if (forPdf) {
            rowHtml = rowHtml.replace(styledRegex, sanitize(display));
          } else {
            rowHtml = rowHtml.replace(styledRegex, '<span class="var-resolved">' + sanitize(display) + '</span>');
          }
        } else {
          rowHtml = rowHtml.replace(styledRegex, '');
        }
        
        // Replace plain text variables
        var plainRegex = new RegExp('\\{\\{' + escapeRegex(col) + '\\}\\}', 'g');
        if (display) {
          if (forPdf) {
            rowHtml = rowHtml.replace(plainRegex, sanitize(display));
          } else {
            rowHtml = rowHtml.replace(plainRegex, '<span class="var-resolved">' + sanitize(display) + '</span>');
          }
        } else {
          rowHtml = rowHtml.replace(plainRegex, '');
        }
      }
      // Resolve images for this row
      rowHtml = resolveImagesInHtml(rowHtml, rowRecord, forPdf);
      output += rowHtml;
    }
    return output;
  }
  
  // Fallback: use all rows from tableData
  if (!tableData || !tableColumns.length) return '';
  
  // Get the number of rows from the first column
  var firstCol = tableColumns[0];
  var rowCount = tableData[firstCol] ? tableData[firstCol].length : 0;
  
  if (rowCount === 0) {
    return '<span style="color:#f59e0b;font-style:italic;">[' + (currentLang === 'fr' ? 'Aucune ligne dans la vue' : 'No rows in view') + ']</span>';
  }
  
  console.log('Using all rows from tableData (no Select By filter):', rowCount);
  
  // Generate output for each row
  var output = '';
  for (var j = 0; j < rowCount; j++) {
    var rowRecord = getRecordAt(j);
    
    // Resolve variables in loopContent for this row
    var rowHtml = loopContent;
    for (var col in rowRecord) {
      var val = rowRecord[col];
      var display = formatValueForDisplay(val);
      
      // Replace styled spans
      var styledRegex = varChipRegex(col);
      if (display) {
        if (forPdf) {
          rowHtml = rowHtml.replace(styledRegex, sanitize(display));
        } else {
          rowHtml = rowHtml.replace(styledRegex, '<span class="var-resolved">' + sanitize(display) + '</span>');
        }
      } else {
        rowHtml = rowHtml.replace(styledRegex, '');
      }
      
      // Replace plain text variables
      var plainRegex = new RegExp('\\{\\{' + escapeRegex(col) + '\\}\\}', 'g');
      if (display) {
        if (forPdf) {
          rowHtml = rowHtml.replace(plainRegex, sanitize(display));
        } else {
          rowHtml = rowHtml.replace(plainRegex, '<span class="var-resolved">' + sanitize(display) + '</span>');
        }
      } else {
        rowHtml = rowHtml.replace(plainRegex, '');
      }
    }
    // Resolve images for this row
    rowHtml = resolveImagesInHtml(rowHtml, rowRecord, forPdf);
    output += rowHtml;
  }
  
  return output;
}

function executeLoop(filterColumn, filterValue, loopContent, forPdf) {
  if (!tableData || !tableColumns.length) return '';
  
  // Find the filter column in tableData
  var filterColData = tableData[filterColumn];
  if (!filterColData) {
    // Column not found - return error message with available columns
    var availableCols = tableColumns.join(', ');
    return '<span style="color:red;">[Colonne "' + filterColumn + '" non trouvée. Colonnes disponibles: ' + availableCols + ']</span>';
  }
  
  // Find all rows where filterColumn matches filterValue
  var matchingIndices = [];
  var sampleValues = [];
  
  for (var i = 0; i < filterColData.length; i++) {
    var cellValue = filterColData[i];
    var cellStr = (cellValue === null || cellValue === undefined) ? '' : String(cellValue);
    
    // Collect sample values for debug (first 3 unique)
    if (sampleValues.length < 3 && sampleValues.indexOf(cellStr) === -1) {
      sampleValues.push(cellStr);
    }
    
    // Normalize for date comparison
    var normalizedCell = normalizeForComparison(cellStr);
    var normalizedFilter = normalizeForComparison(filterValue);
    
    // Check if filter value is a reference display value (e.g., "DUMZ 60")
    // and if so, check if the resolved value matches
    var refMatch = false;
    var meta = columnMetadata[filterColumn];
    if (meta && meta.type) {
      var refTypeMatch = meta.type.match(/^Ref:(.+)$/);
      if (refTypeMatch) {
        var refTableName = refTypeMatch[1];
        var refDisplayData = referenceDisplayValues[refTableName];
        if (refDisplayData) {
          // Check both byVisibleCol and byFirstTextCol for matching filter value
          var allRefMaps = [refDisplayData.byVisibleCol, refDisplayData.byFirstTextCol];
          for (var mapIdx = 0; mapIdx < allRefMaps.length && !refMatch; mapIdx++) {
            var refMap = allRefMaps[mapIdx];
            if (!refMap) continue;
            for (var refId in refMap) {
              var refDisplayVal = refMap[refId];
              if (refDisplayVal === filterValue || 
                  normalizeForComparison(refDisplayVal) === normalizedFilter) {
                // Check if the resolved cell value matches this reference's resolved value
                var resolvedRefVal = lookupRefValue(referenceTables[refTableName], parseInt(refId), findDisplayColumn(referenceTables[refTableName], meta.visibleCol));
                if (cellStr === resolvedRefVal || normalizedCell === normalizeForComparison(resolvedRefVal)) {
                  refMatch = true;
                  break;
                }
              }
            }
          }
        }
      }
    }
    
    // Flexible matching: exact match, contains, normalized match, or reference match
    if (cellStr === filterValue || 
        cellStr.indexOf(filterValue) !== -1 ||
        normalizedCell === normalizedFilter ||
        normalizedCell.indexOf(normalizedFilter) !== -1 ||
        refMatch) {
      matchingIndices.push(i);
    }
  }
  
  if (matchingIndices.length === 0) {
    // No matches found - show sample values to help user
    var sampleStr = sampleValues.map(function(v) { return '"' + v + '"'; }).join(', ');
    return '<span style="color:#f59e0b;font-style:italic;">[Aucune ligne où ' + filterColumn + '="' + filterValue + '". Valeurs existantes: ' + sampleStr + '...]</span>';
  }
  
  // Generate output for each matching row
  var output = '';
  for (var j = 0; j < matchingIndices.length; j++) {
    var rowIndex = matchingIndices[j];
    var rowRecord = getRecordAt(rowIndex);
    
    // Resolve variables in loopContent for this row
    var rowHtml = loopContent;
    for (var col in rowRecord) {
      var val = rowRecord[col];
      var display = formatValueForDisplay(val);
      
      // Replace styled spans
      var styledRegex = varChipRegex(col);
      if (display) {
        if (forPdf) {
          rowHtml = rowHtml.replace(styledRegex, sanitize(display));
        } else {
          rowHtml = rowHtml.replace(styledRegex, '<span class="var-resolved">' + sanitize(display) + '</span>');
        }
      } else {
        rowHtml = rowHtml.replace(styledRegex, '');
      }
      
      // Replace plain text {{col}}
      var plainRegex = new RegExp('\\{\\{' + escapeRegex(col) + '\\}\\}', 'g');
      if (display) {
        if (forPdf) {
          rowHtml = rowHtml.replace(plainRegex, sanitize(display));
        } else {
          rowHtml = rowHtml.replace(plainRegex, '<span class="var-resolved">' + sanitize(display) + '</span>');
        }
      } else {
        rowHtml = rowHtml.replace(plainRegex, '');
      }
    }
    
    // Resolve images for this row
    rowHtml = resolveImagesInHtml(rowHtml, rowRecord, forPdf);
    output += rowHtml;
  }
  
  return output;
}

function resolveTemplate(html, record, forPdf) {
  var resolved = unwrapVarChips(html);
  
  // Process {{#each Column=Value}}...{{/each}} loops first
  resolved = processLoops(resolved, forPdf);
  
  // Remove the green styling spans around {{IMG:...}} before processing
  resolved = resolved.replace(/<span[^>]*style="[^"]*background:#dcfce7[^"]*"[^>]*>(\{\{IMG:[^}]+\}\})<\/span>/g, '$1');
  
  // Process {{IMG:column}} or {{IMG:column:width}} for images
  var imgRegex = /\{\{IMG:([^:}]+)(?::(\d+))?\}\}/g;
  resolved = resolved.replace(imgRegex, function(match, colName, width) {
    var imgValue = record[colName];
    if (!imgValue) {
      return forPdf ? '' : '<span class="var-empty">[IMG: ' + colName + ' vide]</span>';
    }
    
    var imgUrl = resolveImageUrl(imgValue);
    if (!imgUrl) {
      return forPdf ? '' : '<span class="var-empty">[IMG: format non supporté]</span>';
    }
    
    var imgWidth = width ? width + 'px' : 'auto';
    var imgStyle = 'max-width:100%;height:auto;' + (width ? 'width:' + imgWidth + ';' : '');
    return '<img src="' + imgUrl + '" style="' + imgStyle + '" alt="' + colName + '">';
  });
  
  for (var col in record) {
    var val = record[col];
    var display = formatValueForDisplay(val);
    // Replace styled spans (Quill wraps variables in <span style="...">)
    var styledRegex = varChipRegex(col);
    if (display) {
      if (forPdf) {
        resolved = resolved.replace(styledRegex, sanitize(display));
      } else {
        resolved = resolved.replace(styledRegex, '<span class="var-resolved">' + sanitize(display) + '</span>');
      }
    } else {
      if (forPdf) {
        resolved = resolved.replace(styledRegex, '<em>[' + col + ']</em>');
      } else {
        resolved = resolved.replace(styledRegex, '<span class="var-empty">[' + col + ': vide]</span>');
      }
    }
    // Replace plain text {{col}}
    var plainRegex = new RegExp('\\{\\{' + escapeRegex(col) + '\\}\\}', 'g');
    if (display) {
      if (forPdf) {
        resolved = resolved.replace(plainRegex, sanitize(display));
      } else {
        resolved = resolved.replace(plainRegex, '<span class="var-resolved">' + sanitize(display) + '</span>');
      }
    } else {
      if (forPdf) {
        resolved = resolved.replace(plainRegex, '<em>[' + col + ']</em>');
      } else {
        resolved = resolved.replace(plainRegex, '<span class="var-empty">[' + col + ': vide]</span>');
      }
    }
  }
  // For PDF: remove page-break markers (keep them only as split points, not visible)
  if (forPdf) {
    resolved = resolved.replace(/<div[^>]*class="page-break-marker"[^>]*>[\s\S]*?<\/div>/g, '<div style="page-break-after:always;"></div>');
  }
  // For PDF: strip only variable styling (purple colors), keep table styles
  if (forPdf) {
    // Remove variable highlight colors only
    resolved = resolved.replace(/background-color:\s*rgb\(243,\s*232,\s*255\);?/g, '');
    resolved = resolved.replace(/background-color:\s*#f3e8ff;?/g, '');
    resolved = resolved.replace(/color:\s*rgb\(124,\s*58,\s*237\);?/g, '');
    resolved = resolved.replace(/color:\s*#7c3aed;?/g, '');
    // Keep table styles intact - only add border-collapse if missing
    resolved = resolved.replace(/<table(?![^>]*style=)/g, '<table style="border-collapse:collapse;"');
  }
  return resolved;
}

function escapeRegex(str) {
  return str.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

// ---------------------------------------------------------------------------
// Bordures posées en ligne sur une cellule ou un tableau
// ---------------------------------------------------------------------------
// On ne lit JAMAIS el.style.border : dès qu'on écrit « border: none », le
// navigateur le range en propriétés détaillées (border-style, border-width…) et
// le raccourci relu rend une chaîne vide. Le code concluait alors « aucune
// bordure définie » et remettait la bordure noire par défaut — c'est pour cela
// que les bordures invisibles revenaient dans le PDF et que la case se
// retrouvait décochée à la réouverture du réglage.

var BORDER_SIDES = ['Top', 'Right', 'Bottom', 'Left'];

function rgbToHex(c) {
  var m = String(c || '').match(/rgba?\(\s*(\d+)[,\s]+(\d+)[,\s]+(\d+)/);
  if (!m) return c || '';
  return '#' + [m[1], m[2], m[3]].map(function(v) { return ('0' + parseInt(v, 10).toString(16)).slice(-2); }).join('');
}

// null si rien n'est posé sur ce côté, sinon { none } ou { width, style, color }.
function inlineBorderSide(el, side) {
  var st = el.style['border' + side + 'Style'], wd = el.style['border' + side + 'Width'], co = el.style['border' + side + 'Color'];
  if (!st && !wd && !co) return null;
  if (st === 'none' || st === 'hidden' || wd === '0px' || co === 'transparent') return { none: true };
  return { none: false, width: (wd && wd !== 'medium') ? wd : '1px', style: st || 'solid', color: rgbToHex(co) || '#000000' };
}

function hasInlineBorder(el) {
  return BORDER_SIDES.some(function(s) { return inlineBorderSide(el, s) !== null; });
}

// Bordure d'un élément sous la forme « 1px solid #000000 » ou « none » ;
// chaîne vide si rien n'est posé. On retient le premier côté visible : c'est ce
// que les réglages affichent comme valeur courante.
function inlineBorderCss(el) {
  var sides = BORDER_SIDES.map(function(s) { return inlineBorderSide(el, s); }).filter(Boolean);
  if (!sides.length) return '';
  var visible = sides.filter(function(s) { return !s.none; })[0];
  return visible ? visible.width + ' ' + visible.style + ' ' + visible.color : 'none';
}

// Un changement fait directement dans le DOM de l'éditeur ne déclenche rien :
// sans cela, la sauvegarde automatique ignorait le réglage.
function notifyEditorChange(editor) {
  try {
    if (editor && typeof editor.synchronizeValues === 'function') editor.synchronizeValues();
    if (editor && editor.e) editor.e.fire('change');
  } catch (e) { scheduleAutoSave(); }
}

// ---------------------------------------------------------------------------
// Puces de variable
// ---------------------------------------------------------------------------
// Dans l'éditeur, une variable est entourée d'un <span> décoratif non modifiable
// (fond coloré, coins arrondis). À la fusion ce <span> doit disparaître, mais pas
// la mise en forme que l'utilisateur a voulue pour le champ.

var VAR_CHIP_OPEN = '<span(?=[^>]*(?:contenteditable="false"|border-radius))[^>]*>';
var VAR_CHIP_COLORS = ['#7c3aed', '#166534', '#92400e', '#1e40af'];   // couleurs propres aux puces

// Ne retire que les puces : un <span> de mise en forme autour de {{...}} reste.
function varChipRegex(name) {
  return new RegExp(VAR_CHIP_OPEN + '\\{\\{' + escapeRegex(name) + '\\}\\}</span>', 'g');
}

// Mise en forme voulue par l'utilisateur et portée par la puce elle-même.
function chipUserStyle(openTag) {
  var m = openTag.match(/style="([^"]*)"/i);
  if (!m) return '';
  var holder = document.createElement('span');
  holder.setAttribute('style', m[1].replace(/&quot;/g, '"'));
  var s = holder.style, out = [];
  if (s.fontFamily) out.push('font-family:' + s.fontFamily);
  if (s.fontSize) out.push('font-size:' + s.fontSize);
  if (s.fontStyle) out.push('font-style:' + s.fontStyle);
  if (s.textDecorationLine || s.textDecoration) out.push('text-decoration:' + (s.textDecorationLine || s.textDecoration));
  // Le gras et la couleur ne comptent que s'ils diffèrent de l'habillage de la puce.
  if (s.fontWeight && s.fontWeight !== '600') out.push('font-weight:' + s.fontWeight);
  if (s.color && VAR_CHIP_COLORS.indexOf(rgbToHex(s.color).toLowerCase()) === -1) out.push('color:' + s.color);
  return out.join(';').replace(/"/g, '&quot;');
}

// Les puces d'image ({{IMG:...}}) sont laissées au code qui traite les images.
// Retire les puces en gardant ce qu'elles contiennent, balises de mise en forme
// comprises : « <puce><span style="font-family:Arial">{{Nom}}</span></puce> »
// devient « <span style="font-family:Arial">{{Nom}}</span> ».
function unwrapVarChips(html) {
  var inline = '(?:span|strong|em|b|i|u|s|font)';
  var re = new RegExp('(' + VAR_CHIP_OPEN + ')((?:<' + inline + '[^>]*>)*)(\\{\\{(?![#/]|IMG:)[^{}]+\\}\\})((?:</' + inline + '>)*)</span>', 'g');
  return String(html || '').replace(re, function(all, open, before, placeholder, after) {
    var inner = before + placeholder + after;
    var style = chipUserStyle(open);
    return style ? '<span style="' + style + '">' + inner + '</span>' : inner;
  });
}

// Jodit ne met pas en forme un élément non modifiable : une police appliquée à
// un paragraphe sautait donc par-dessus les variables, qui sortaient toujours
// dans la police par défaut. On lève le verrou le temps de la commande.
var VAR_FORMAT_COMMANDS = ['fontname', 'fontsize', 'bold', 'italic', 'underline', 'strikethrough', 'forecolor', 'background', 'removeformat', 'subscript', 'superscript'];

function editorVarChips(editor) {
  return Array.prototype.filter.call(editor.editor.querySelectorAll('span'), function(sp) {
    return /border-radius/.test(sp.getAttribute('style') || '') && /^\s*\{\{(?![#/])[^{}]+\}\}\s*$/.test(sp.textContent);
  });
}
function unlockVarChips(editor) {
  editorVarChips(editor).forEach(function(sp) { sp.removeAttribute('contenteditable'); });
}
function lockVarChips(editor) {
  editorVarChips(editor).forEach(function(sp) {
    // Les puces d'image n'ont jamais été verrouillées : on ne change pas leur comportement.
    if (!/\{\{IMG:/.test(sp.textContent)) sp.setAttribute('contenteditable', 'false');
  });
}

function renderPreview() {
  // Get current template from editor
  if (editorInstance) {
    templateHtml = getEditorHtml();
  }

  var count = getRecordCount();
  document.getElementById('record-total').textContent = count;

  var wrapper = document.getElementById('preview-pages-wrapper');

  // Sync preview format with editor format
  var editorFormat = document.getElementById('editor-page-format');
  if (editorFormat && wrapper) {
    var fmt = editorFormat.value;
    wrapper.className = 'preview-pages-wrapper';
    if (fmt === 'a4') wrapper.classList.add('preview-format-a4');
    else if (fmt === 'letter') wrapper.classList.add('preview-format-letter');
  }

  if (!templateHtml || !selectedTable || count === 0) {
    removePreviewPages(wrapper);
    var emptyPage = document.createElement('div');
    emptyPage.className = 'preview-page';
    emptyPage.innerHTML = '<p style="color:#94a3b8; text-align:center; padding:40px;">' + t('previewEmpty') + '</p>';
    wrapper.appendChild(emptyPage);
    document.getElementById('record-current').textContent = '0';
    if (showPreviewRulers) setTimeout(positionPreviewRulers, 50);
    return;
  }

  if (currentRecordIndex >= count) currentRecordIndex = count - 1;
  if (currentRecordIndex < 0) currentRecordIndex = 0;

  document.getElementById('record-current').textContent = currentRecordIndex + 1;

  var record = getRecordAt(currentRecordIndex);
  var resolved = resolveTemplate(templateHtml, record);

  // Split at explicit page break markers first
  var explicitPages = splitOnPageBreaks(resolved);
  
  // Then auto-paginate each section that overflows
  var pages = [];
  for (var ep = 0; ep < explicitPages.length; ep++) {
    var subPages = autoPageBreak(explicitPages[ep], wrapper);
    pages = pages.concat(subPages);
  }
  // Remove blank pages
  pages = pages.filter(function(p) {
    var tmp = document.createElement('div');
    tmp.innerHTML = p;
    return tmp.textContent.trim().length > 0 || tmp.querySelector('img, table');
  });
  
  var html = '';
  for (var p = 0; p < pages.length; p++) {
    html += '<div class="preview-page">' + pages[p] + '</div>';
    html += '<div class="preview-page-number">' +
      (currentLang === 'fr' ? 'Page ' : 'Page ') + (p + 1) + ' / ' + pages.length +
      '</div>';
  }
  removePreviewPages(wrapper);
  var temp = document.createElement('div');
  temp.innerHTML = html;
  while (temp.firstChild) {
    wrapper.appendChild(temp.firstChild);
  }
  if (showPreviewRulers) setTimeout(positionPreviewRulers, 50);
}

function removePreviewPages(wrapper) {
  var pages = wrapper.querySelectorAll('.preview-page, .preview-page-number');
  for (var i = 0; i < pages.length; i++) {
    pages[i].remove();
  }
}

function splitOnPageBreaks(html) {
  var parts = html.split(/<div[^>]*class="page-break-marker"[^>]*>[\s\S]*?<\/div>/g);
  parts = parts.reduce(function(acc, part) {
    var subParts = part.split(/<div[^>]*style="[^"]*page-break-after:\s*always[^"]*"[^>]*>\s*<\/div>/g);
    return acc.concat(subParts);
  }, []);
  parts = parts.reduce(function(acc, part) {
    var subParts = part.split(/<hr[^>]*style="[^"]*page-break[^"]*"[^>]*\/?>/g);
    return acc.concat(subParts);
  }, []);
  return parts.filter(function(p) { return p.trim().length > 0; });
}

function autoPageBreak(html, wrapper) {
  var isLetter = wrapper.classList.contains('preview-format-letter');
  var pageHeight = isLetter ? 1056 : 1123;
  var paddingTop = 40, paddingBottom = 40;
  var maxH = pageHeight - paddingTop - paddingBottom;
  var pageW = isLetter ? '816px' : '794px';
  
  // Hidden measurer with same styles as preview-page
  var m = document.createElement('div');
  m.style.cssText = 'position:absolute;left:-9999px;top:-9999px;width:' + pageW + ';padding:0 60px;font-family:Times New Roman,Times,serif;font-size:14px;line-height:1.6;visibility:hidden;';
  document.body.appendChild(m);
  
  var container = document.createElement('div');
  container.innerHTML = html;
  
  var pages = [];
  var curHtml = '';
  var curH = 0;
  
  var children = Array.prototype.slice.call(container.childNodes);
  
  for (var i = 0; i < children.length; i++) {
    var child = children[i];
    var childOuterHtml = child.outerHTML || child.textContent || '';
    if (!childOuterHtml.trim()) continue;
    
    // Measure child height
    m.innerHTML = childOuterHtml;
    var cH = m.offsetHeight;
    
    // Case 1: fits on current page
    if (curH + cH <= maxH) {
      curHtml += childOuterHtml;
      curH += cH;
      continue;
    }
    
    // Case 2: doesn't fit, and it's a TABLE -> split rows
    if (child.nodeName === 'TABLE') {
      var tPages = splitTableAcrossPages(child, m, maxH, curH);
      if (tPages.length > 0) {
        // First chunk goes with current page content
        curHtml += tPages[0];
        pages.push(curHtml);
        // Middle chunks are their own pages
        for (var t = 1; t < tPages.length - 1; t++) {
          pages.push(tPages[t]);
        }
        // Last chunk starts the next page (unless only 1 chunk)
        if (tPages.length > 1) {
          curHtml = tPages[tPages.length - 1];
          // Measure last chunk to know remaining height
          m.innerHTML = curHtml;
          curH = m.offsetHeight;
        } else {
          curHtml = '';
          curH = 0;
        }
      }
      continue;
    }
    
    // Case 3: non-table element doesn't fit -> push current page, start new
    if (curHtml.trim()) {
      pages.push(curHtml);
    }
    curHtml = childOuterHtml;
    curH = cH;
  }
  
  if (curHtml.trim()) {
    pages.push(curHtml);
  }
  
  document.body.removeChild(m);
  return pages.length > 0 ? pages : [html];
}

function splitTableAcrossPages(table, measurer, maxH, startH) {
  var thead = table.querySelector('thead');
  var theadHtml = thead ? thead.outerHTML : '';
  
  // Measure thead
  var theadH = 0;
  if (thead) {
    measurer.innerHTML = '<table style="border-collapse:collapse;width:100%">' + theadHtml + '</table>';
    theadH = measurer.offsetHeight;
  }
  
  // Collect body rows (exclude thead rows)
  var allRows = table.querySelectorAll('tr');
  var bodyRows = [];
  for (var r = 0; r < allRows.length; r++) {
    if (!thead || !thead.contains(allRows[r])) {
      bodyRows.push(allRows[r]);
    }
  }
  
  // Build table opening tag preserving original attributes
  var attrs = '';
  for (var a = 0; a < table.attributes.length; a++) {
    var attr = table.attributes[a];
    if (attr.name === 'style') {
      attrs += ' style="border-collapse:collapse;width:100%;' + attr.value + '"';
    } else {
      attrs += ' ' + attr.name + '="' + attr.value + '"';
    }
  }
  if (attrs.indexOf('style') === -1) {
    attrs += ' style="border-collapse:collapse;width:100%"';
  }
  var tOpen = '<table' + attrs + '>';
  
  var pages = [];
  var curRows = '';
  var curH = startH + theadH;
  
  for (var r = 0; r < bodyRows.length; r++) {
    var rowHtml = bodyRows[r].outerHTML;
    
    // Measure this row
    measurer.innerHTML = '<table style="border-collapse:collapse;width:100%"><tbody>' + rowHtml + '</tbody></table>';
    var rH = measurer.offsetHeight;
    
    // Would this row overflow?
    if (curH + rH > maxH && curRows.length > 0) {
      pages.push(tOpen + theadHtml + '<tbody>' + curRows + '</tbody></table>');
      curRows = '';
      curH = theadH; // new page starts with thead
    }
    
    curRows += rowHtml;
    curH += rH;
  }
  
  // Don't forget remaining rows!
  if (curRows.length > 0) {
    pages.push(tOpen + theadHtml + '<tbody>' + curRows + '</tbody></table>');
  }
  
  return pages.length > 0 ? pages : [table.outerHTML];
}

function prevRecord() {
  if (currentRecordIndex > 0) {
    currentRecordIndex--;
    renderPreview();
  }
}

function nextRecord() {
  var count = getRecordCount();
  if (currentRecordIndex < count - 1) {
    currentRecordIndex++;
    renderPreview();
  }
}

// =============================================================================
// PDF GENERATION
// =============================================================================

async function generateSinglePdf() {
  if (!templateHtml || !selectedTable) {
    showToast(t('noTemplate'), 'error');
    return;
  }
  var count = getRecordCount();
  if (count === 0) {
    showToast(t('noData'), 'error');
    return;
  }

  var record = getRecordAt(currentRecordIndex);
  // Use async version to wait for linked table data
  var resolved = await resolveTemplateAsync(templateHtml, record, true);
  await generatePdfFromHtml(resolved, 'document_' + (currentRecordIndex + 1) + '.pdf');
}

function cancelPdf() {
  pdfCancelled = true;
}

async function generatePdf() {
  if (!templateHtml && editorInstance) {
    templateHtml = getEditorHtml();
  }
  if (!templateHtml || !selectedTable) {
    showToast(t('noTemplate'), 'error');
    return;
  }
  var count = getRecordCount();
  if (count === 0) {
    showToast(t('noData'), 'error');
    return;
  }

  var mode = document.getElementById('pdf-mode').value;
  var filename = document.getElementById('pdf-filename').value.trim() || 'document_publipostage';
  var pageSize = document.getElementById('pdf-page-size').value;

  var btn = document.getElementById('pdf-generate-btn');
  var cancelBtn = document.getElementById('pdf-cancel-btn');
  btn.disabled = true;
  cancelBtn.classList.remove('hidden');
  pdfCancelled = false;
  var progressBar = document.getElementById('pdf-progress');
  var progressFill = document.getElementById('pdf-progress-fill');
  var messageDiv = document.getElementById('pdf-message');
  progressBar.classList.remove('hidden');
  messageDiv.classList.remove('hidden');

  var pagesGenerated = 0;

  try {
    var jsPDF = window.jspdf.jsPDF;
    var orientation = 'portrait';
    var format = pageSize === 'a4' ? 'a4' : 'letter';

    var startIdx = 0;
    var endIdx = count;
    if (mode === 'current') {
      startIdx = currentRecordIndex;
      endIdx = currentRecordIndex + 1;
    }

    var totalPages = endIdx - startIdx;
    var pdf = new jsPDF({ orientation: orientation, unit: 'mm', format: format });
    var pageWidth = pdf.internal.pageSize.getWidth();
    var pageHeight = pdf.internal.pageSize.getHeight();

    for (var i = startIdx; i < endIdx; i++) {
      // Check cancel
      if (pdfCancelled) break;

      var progress = Math.round(((i - startIdx + 1) / totalPages) * 100);
      progressFill.style.width = progress + '%';
      messageDiv.innerHTML = '<div class="message message-info">' +
        t('pdfGenerating').replace('{current}', i - startIdx + 1).replace('{total}', totalPages) + '</div>';

      var record = getRecordAt(i);
      // Use async version to wait for linked table data
      var resolved = await resolveTemplateAsync(templateHtml, record, true);

      // Render using block-aware page breaking
      if (i > startIdx) {
        pdf.addPage();
      }
      await renderHtmlToPdfPages(resolved, pdf, pageWidth, pageHeight, pageSize);

      pagesGenerated = i - startIdx + 1;

      // Yield to UI
      await new Promise(function(resolve) { setTimeout(resolve, 50); });
    }

    // Save (full or partial)
    pdf.save(filename + '.pdf');

    if (pdfCancelled && pagesGenerated > 0) {
      progressFill.style.width = Math.round((pagesGenerated / totalPages) * 100) + '%';
      messageDiv.innerHTML = '<div class="message message-warning" style="background:#fffbeb;color:#92400e;border:1px solid #fde68a;">' +
        t('pdfCancelled').replace('{count}', pagesGenerated) + '</div>';
      showToast(t('pdfCancelled').replace('{count}', pagesGenerated), 'warning');
    } else {
      progressFill.style.width = '100%';
      messageDiv.innerHTML = '<div class="message message-success">' +
        t('pdfDone').replace('{count}', totalPages) + '</div>';
      showToast(t('pdfDone').replace('{count}', totalPages), 'success');
    }

  } catch (error) {
    console.error('PDF generation error:', error);
    messageDiv.innerHTML = '<div class="message message-error">' + t('pdfError') + sanitize(error.message) + '</div>';
    showToast(t('pdfError') + error.message, 'error');
  } finally {
    btn.disabled = false;
    cancelBtn.classList.add('hidden');
    pdfCancelled = false;
  }
}

async function generatePdfFromHtml(html, filename) {
  try {
    var jsPDF = window.jspdf.jsPDF;
    var pageSize = document.getElementById('pdf-page-size').value;
    var format = pageSize === 'a4' ? 'a4' : 'letter';

    var pdf = new jsPDF({ orientation: 'portrait', unit: 'mm', format: format });
    var pageWidth = pdf.internal.pageSize.getWidth();
    var pageHeight = pdf.internal.pageSize.getHeight();

    await renderHtmlToPdfPages(html, pdf, pageWidth, pageHeight, pageSize);

    pdf.save(filename);
    showToast('PDF généré !', 'success');

  } catch (error) {
    console.error('PDF error:', error);
    showToast(t('pdfError') + error.message, 'error');
  }
}

// =============================================================================
// BLOCK-AWARE PDF PAGE RENDERING
// =============================================================================

async function renderHtmlToPdfPages(html, pdf, pageWidth, pageHeight, pageSize) {
  var margin = 10; // mm
  var imgWidth = pageWidth - (margin * 2);
  var availableHeight = pageHeight - (margin * 2);
  var pixelWidth = (pageSize === 'a4' ? 794 : 816);
  var baseCss = 'position:absolute;left:-9999px;top:0;width:' + pixelWidth + 'px;padding:40px 60px;font-family:"Times New Roman",Times,serif;font-size:14px;line-height:1.6;background:white;';

  // Use the same auto-pagination as preview
  var explicitPages = splitOnPageBreaks(html);
  
  // Create a temporary wrapper to pass to autoPageBreak
  var fakeWrapper = document.createElement('div');
  fakeWrapper.classList.add(pageSize === 'letter' ? 'preview-format-letter' : 'preview-format-a4');
  
  var pages = [];
  for (var ep = 0; ep < explicitPages.length; ep++) {
    var subPages = autoPageBreak(explicitPages[ep], fakeWrapper);
    pages = pages.concat(subPages);
  }
  // Remove blank pages
  pages = pages.filter(function(p) {
    var tmp = document.createElement('div');
    tmp.innerHTML = p;
    return tmp.textContent.trim().length > 0 || tmp.querySelector('img, table');
  });

  for (var s = 0; s < pages.length; s++) {
    if (s > 0) {
      pdf.addPage();
    }

    // Render this page to canvas
    var tempDiv = document.createElement('div');
    tempDiv.style.cssText = baseCss;
    tempDiv.innerHTML = pages[s];
    
    // Pre-style tables and cells before appending to DOM
    var tables = tempDiv.querySelectorAll('table');
    tables.forEach(function(table) {
      table.style.width = '100%';
      table.style.borderCollapse = 'collapse';
      table.style.tableLayout = 'auto';
      table.style.pageBreakInside = 'avoid';
      
      // Check if table has a custom border
      var tableBorder = inlineBorderCss(table);
      var hasTableBorder = tableBorder && tableBorder !== 'none';
      
      // Apply cell styles
      var cells = table.querySelectorAll('td, th');
      cells.forEach(function(cell) {
        // Check if cell has ANY border style (individual or shorthand)
        var hasCellBorder = hasInlineBorder(cell);
        
        // If table has custom border, apply same border to cells (no default black)
        if (hasTableBorder && !hasCellBorder) {
          cell.style.border = tableBorder;
        } else if (!hasCellBorder && !hasTableBorder) {
          // Only apply default black border if no table border and no cell border
          cell.style.border = '1px solid #000';
        }
        // If cell has its own border, keep it as is
        
        if (!cell.style.padding) {
          cell.style.padding = '4px 8px';
        }
      });
    });
    var cells = tempDiv.querySelectorAll('td, th');
    cells.forEach(function(cell) {
      
      // Handle vertical text BEFORE rendering - html2canvas doesn't support writing-mode
      var writingMode = cell.style.writingMode;
      if (writingMode === 'vertical-rl' || writingMode === 'vertical-lr') {
        // Get the text content to calculate dimensions
        var textContent = cell.textContent || cell.innerText || '';
        textContent = textContent.trim();
        
        // Calculate required height based on text length (approx 8px per character)
        var textWidth = textContent.length * 8;
        var requiredHeight = Math.max(textWidth + 20, 60); // Add padding
        
        // Reset writing-mode on the cell
        cell.style.writingMode = 'horizontal-tb';
        cell.style.textOrientation = 'mixed';
        cell.style.transform = '';
        
        // Set cell dimensions to accommodate rotated text
        cell.style.height = requiredHeight + 'px';
        cell.style.minHeight = requiredHeight + 'px';
        cell.style.width = '40px';
        cell.style.minWidth = '40px';
        cell.style.verticalAlign = 'middle';
        cell.style.textAlign = 'center';
        cell.style.position = 'relative';
        cell.style.overflow = 'visible';
        
        // Create a wrapper div with rotation
        var wrapper = document.createElement('div');
        wrapper.style.position = 'absolute';
        wrapper.style.left = '50%';
        wrapper.style.top = '50%';
        wrapper.style.whiteSpace = 'nowrap';
        wrapper.style.transformOrigin = 'center center';
        
        if (writingMode === 'vertical-rl') {
          wrapper.style.transform = 'translate(-50%, -50%) rotate(-90deg)';
        } else {
          wrapper.style.transform = 'translate(-50%, -50%) rotate(90deg)';
        }
        
        wrapper.textContent = textContent;
        cell.innerHTML = '';
        cell.appendChild(wrapper);
      }
    });
    
    // Pre-style images
    var images = tempDiv.querySelectorAll('img');
    images.forEach(function(img) {
      img.style.maxWidth = '100%';
      img.style.height = 'auto';
    });
    
    document.body.appendChild(tempDiv);

    // Convert images to data URLs to avoid CORS issues
    if (images.length > 0) {
      await Promise.all(Array.from(images).map(async function(img) {
        var originalSrc = img.src;
        if (!originalSrc || originalSrc.indexOf('data:') === 0) {
          return; // Already a data URL or no src
        }
        
        try {
          // Try to fetch the image and convert to data URL
          // (v2 : sans les cookies de l'utilisateur, l'adresse de l'image étant choisie dans le modèle ou les données)
          var response = await fetch(originalSrc, { mode: 'cors', credentials: 'omit' });
          if (response.ok) {
            var blob = await response.blob();
            var dataUrl = await new Promise(function(resolve) {
              var reader = new FileReader();
              reader.onloadend = function() { resolve(reader.result); };
              reader.readAsDataURL(blob);
            });
            img.src = dataUrl;
          }
        } catch (e) {
          console.warn('Could not convert image to data URL:', originalSrc, e);
          // Try loading normally as fallback
        }
        
        // Wait for image to be ready
        if (!img.complete) {
          await new Promise(function(resolve) {
            img.onload = resolve;
            img.onerror = function() {
              console.warn('Image failed to load:', originalSrc);
              resolve();
            };
          });
        }
      }));
    }

    // Give extra time for tables and complex layouts to render
    await new Promise(function(resolve) { setTimeout(resolve, 150); });

    var canvas = await html2canvas(tempDiv, {
      scale: 2,
      useCORS: true,
      allowTaint: true,
      logging: false,
      backgroundColor: '#ffffff',
      scrollX: 0,
      scrollY: 0,
      windowWidth: tempDiv.scrollWidth,
      windowHeight: tempDiv.scrollHeight,
      onclone: function(clonedDoc, clonedElement) {
        // Ensure tables are fully visible in the cloned element
        var clonedTables = clonedElement.querySelectorAll('table');
        clonedTables.forEach(function(table) {
          table.style.width = '100%';
          table.style.borderCollapse = 'collapse';
          table.style.tableLayout = 'auto';
          table.style.display = 'table';
          table.style.visibility = 'visible';
        });
        // Ensure all rows are visible
        var clonedRows = clonedElement.querySelectorAll('tr');
        clonedRows.forEach(function(row) {
          row.style.display = 'table-row';
          row.style.visibility = 'visible';
        });
        // Ensure all cells are visible (preserve existing borders)
        var clonedCells = clonedElement.querySelectorAll('td, th');
        clonedCells.forEach(function(cell) {
          // Only set border if none exists
          if (!hasInlineBorder(cell)) {
            cell.style.border = '1px solid #000';
          }
          if (!cell.style.padding) {
            cell.style.padding = '4px 8px';
          }
          cell.style.display = 'table-cell';
          cell.style.visibility = 'visible';
          
          // Handle vertical text for PDF - html2canvas doesn't support writing-mode
          // Convert to rotated text using transform instead
          var writingMode = cell.style.writingMode;
          if (writingMode === 'vertical-rl' || writingMode === 'vertical-lr') {
            // Get the text content
            var textContent = cell.textContent || cell.innerText;
            var cellHeight = cell.offsetHeight || 60;
            var cellWidth = cell.offsetWidth || 30;
            
            // Reset writing-mode and use transform rotation instead
            cell.style.writingMode = 'horizontal-tb';
            cell.style.textOrientation = 'mixed';
            
            // Create a wrapper span with rotation
            var wrapper = document.createElement('span');
            wrapper.style.display = 'inline-block';
            wrapper.style.whiteSpace = 'nowrap';
            
            if (writingMode === 'vertical-rl') {
              // Bottom to top: rotate -90deg
              wrapper.style.transform = 'rotate(-90deg)';
              wrapper.style.transformOrigin = 'center center';
            } else {
              // Top to bottom (vertical-lr with 180deg): rotate 90deg
              wrapper.style.transform = 'rotate(90deg)';
              wrapper.style.transformOrigin = 'center center';
            }
            
            wrapper.textContent = textContent;
            cell.innerHTML = '';
            cell.appendChild(wrapper);
            
            // Adjust cell dimensions for rotated content
            cell.style.verticalAlign = 'middle';
            cell.style.textAlign = 'center';
            cell.style.overflow = 'visible';
          }
        });
        // Ensure images are visible
        var clonedImages = clonedElement.querySelectorAll('img');
        clonedImages.forEach(function(img) {
          img.style.maxWidth = '100%';
          img.style.visibility = 'visible';
        });
      }
    });

    document.body.removeChild(tempDiv);

    var blockImgHeight = (canvas.height * imgWidth) / canvas.width;
    var imgData = canvas.toDataURL('image/jpeg', 0.95);

    // Each page is pre-paginated to fit within A4/Letter height
    // Just render it at the top of the current PDF page
    pdf.addImage(imgData, 'JPEG', margin, margin, imgWidth, Math.min(blockImgHeight, availableHeight));
  }
}

function splitHtmlIntoPageSections(html) {
  // Create a temporary container to parse the HTML
  var container = document.createElement('div');
  container.innerHTML = html;

  var sections = [];
  var currentHtml = '';
  var hasExplicitPageBreak = false;

  var children = container.childNodes;
  for (var i = 0; i < children.length; i++) {
    var node = children[i];

    // Check for explicit page break (hr with page-break-after or page-break-before)
    if (node.nodeType === 1) { // Element node
      var style = node.getAttribute('style') || '';
      var tagName = node.tagName.toLowerCase();

      // Detect page break elements (manual markers, Word imports, hr with page-break)
      var classList = node.className || '';
      if (classList.indexOf('page-break-marker') !== -1 ||
          style.indexOf('page-break-after') !== -1 ||
          style.indexOf('page-break-before') !== -1 ||
          (tagName === 'hr' && style.indexOf('page-break') !== -1)) {
        // Push current accumulated content
        if (currentHtml.trim()) {
          sections.push({ html: currentHtml, isPageBreak: false });
          currentHtml = '';
        }
        sections.push({ html: '', isPageBreak: true });
        hasExplicitPageBreak = true;
        continue;
      }
    }

    // Accumulate ALL content (including tables) as one block
    // This prevents unnecessary page breaks
    if (node.nodeType === 1) {
      currentHtml += node.outerHTML;
    } else if (node.nodeType === 3 && node.textContent.trim()) {
      currentHtml += node.textContent;
    }
  }

  // Push remaining content
  if (currentHtml.trim()) {
    sections.push({ html: currentHtml, isPageBreak: false });
  }

  // If no sections were created, return the whole HTML as one section
  if (sections.length === 0) {
    sections.push({ html: html, isPageBreak: false });
  }

  return sections;
}

// =============================================================================
// HELP GUIDE
// =============================================================================

function openHelpGuide() {
  var overlay = document.getElementById('help-guide-overlay');
  var content = document.getElementById('help-guide-content');
  
  if (currentLang === 'fr') {
    content.innerHTML = getHelpGuideFR();
  } else {
    content.innerHTML = getHelpGuideEN();
  }
  
  overlay.classList.remove('hidden');
}

function closeHelpGuide(event) {
  if (event && event.target !== document.getElementById('help-guide-overlay')) return;
  document.getElementById('help-guide-overlay').classList.add('hidden');
}

function getHelpGuideFR() {
  return `
    <style>
      .help-section { margin-bottom: 20px; }
      .help-section h4 { color: #7c3aed; margin-bottom: 8px; font-size: 14px; border-bottom: 1px solid #e2e8f0; padding-bottom: 4px; }
      .help-table { width: 100%; border-collapse: collapse; margin: 10px 0; font-size: 12px; }
      .help-table th { background: #f1f5f9; text-align: left; padding: 8px; border: 1px solid #e2e8f0; }
      .help-table td { padding: 8px; border: 1px solid #e2e8f0; }
      .help-table code { background: #fef3c7; padding: 2px 6px; border-radius: 3px; font-family: monospace; }
      .help-tip { background: #f0fdf4; border: 1px solid #86efac; border-radius: 6px; padding: 10px; margin: 10px 0; font-size: 12px; }
      .help-tip strong { color: #166534; }
    </style>
    
    <div class="help-section">
      <h4>🚀 Démarrage rapide</h4>
      <ol style="margin-left: 20px;">
        <li>Sélectionnez une <strong>table source</strong> dans le menu déroulant</li>
        <li>Créez votre document dans l'<strong>éditeur</strong> (ou importez un fichier Word)</li>
        <li>Cliquez sur les <strong>variables</strong> pour les insérer dans le document</li>
        <li>Allez dans <strong>Prévisualisation</strong> pour voir le résultat avec les vraies données</li>
        <li>Allez dans <strong>Générer PDF</strong> pour exporter</li>
      </ol>
    </div>
    
    <div class="help-section">
      <h4>📝 Variables simples</h4>
      <table class="help-table">
        <tr><th>Syntaxe</th><th>Description</th><th>Exemple</th></tr>
        <tr><td><code>{{NomColonne}}</code></td><td>Affiche la valeur de la colonne</td><td><code>{{Nom}}</code> → "Martin"</td></tr>
        <tr><td><code>{{Date}}</code></td><td>Les dates sont formatées automatiquement</td><td><code>{{DateCommande}}</code> → "15/02/2026"</td></tr>
        <tr><td><code>{{Booleen}}</code></td><td>Affiché selon le format choisi (Oui/Non ou ☑/☐)</td><td><code>{{Actif}}</code> → "Oui"</td></tr>
      </table>
    </div>
    
    <div class="help-section">
      <h4>🖼️ Images dynamiques</h4>
      <table class="help-table">
        <tr><th>Syntaxe</th><th>Description</th></tr>
        <tr><td><code>{{IMG:NomColonne}}</code></td><td>Affiche une image depuis l'URL stockée dans la colonne</td></tr>
        <tr><td><code>{{IMG:NomColonne:150}}</code></td><td>Affiche l'image avec une largeur de 150 pixels</td></tr>
      </table>
      <div class="help-tip">
        <strong>💡 Formats supportés :</strong> URLs web (https://...), Attachments Grist, chemins relatifs avec URL de base (configurée dans les options PDF)
      </div>
    </div>
    
    <div class="help-section">
      <h4>🔄 Boucles (répéter des données)</h4>
      <table class="help-table">
        <tr><th>Syntaxe</th><th>Description</th></tr>
        <tr><td><code>{{#each}}...{{/each}}</code></td><td>Boucle sur toutes les lignes de la table</td></tr>
        <tr><td><code>{{#each Colonne=Valeur}}...{{/each}}</code></td><td>Boucle filtrée (ex: <code>{{#each Statut=Actif}}</code>)</td></tr>
        <tr><td><code>{{#each @Table.ColonneRef}}...{{/each}}</code></td><td>Boucle sur une table liée (ex: <code>{{#each @Commandes.Client}}</code>)</td></tr>
      </table>
      <div class="help-tip">
        <strong>💡 Exemple de tableau avec boucle :</strong><br>
        Créez un tableau, mettez <code>{{#each}}</code> dans la première cellule de la ligne de données, 
        les variables <code>{{Colonne}}</code> dans les autres cellules, et <code>{{/each}}</code> dans la dernière cellule.
      </div>
    </div>
    
    <div class="help-section">
      <h4>📊 Boutons de tableau</h4>
      <table class="help-table">
        <tr><th>Bouton</th><th>Fonction</th></tr>
        <tr><td><strong>table</strong></td><td>Créer un tableau standard</td></tr>
        <tr><td><strong>tablelayout</strong></td><td>Mise en page (2 colonnes, 3 colonnes, sidebar) pour disposer du contenu côte à côte</td></tr>
        <tr><td><strong>nestedtable</strong></td><td>Insérer un tableau à l'intérieur d'une cellule</td></tr>
        <tr><td><strong>tableborder</strong></td><td>Personnaliser les bordures de tout le tableau (couleur, épaisseur, visibilité)</td></tr>
        <tr><td><strong>cellborder</strong></td><td>Personnaliser les bordures d'une cellule (couleur, épaisseur, côtés)</td></tr>
        <tr><td><strong>columnwidth</strong></td><td>Définir une largeur fixe pour une colonne (en px ou %)</td></tr>
      </table>
    </div>
    
    <div class="help-section">
      <h4>🎨 Boutons de formatage</h4>
      <table class="help-table">
        <tr><th>Bouton</th><th>Fonction</th></tr>
        <tr><td><strong>verticaltext</strong></td><td>Orienter le texte verticalement dans une cellule</td></tr>
        <tr><td><strong>pagebreak</strong></td><td>Insérer un saut de page pour le PDF</td></tr>
        <tr><td><strong>insertparagraph</strong></td><td>Ajouter un paragraphe après un tableau (utile quand le curseur est bloqué)</td></tr>
      </table>
    </div>
    
    <div class="help-section">
      <h4>📄 Génération PDF</h4>
      <table class="help-table">
        <tr><th>Option</th><th>Description</th></tr>
        <tr><td><strong>Format</strong></td><td>A4 ou Letter</td></tr>
        <tr><td><strong>Mode</strong></td><td>Un seul PDF avec tous les enregistrements, ou l'enregistrement actuel uniquement</td></tr>
        <tr><td><strong>Nom du fichier</strong></td><td>Vous pouvez utiliser des variables : <code>Facture_{{Nom}}.pdf</code></td></tr>
        <tr><td><strong>URL base images</strong></td><td>Pour les chemins relatifs (ex: photo.jpg → URL/photo.jpg)</td></tr>
      </table>
    </div>
    
    <div class="help-section">
      <h4>💾 Sauvegarde</h4>
      <p>Le modèle est automatiquement sauvegardé dans le stockage local du navigateur, par table. 
      Vous pouvez aussi utiliser le bouton "Sauvegarder le modèle" pour forcer la sauvegarde.</p>
    </div>
  `;
}

// =============================================================================
// STICKY TOOLBAR
// =============================================================================

function initStickyToolbar() {
  // Wait for Jodit to be initialized
  setTimeout(function() {
    var toolbar = document.querySelector('.jodit-toolbar__box');
    if (!toolbar) return;
    
    var toolbarHeight = toolbar.offsetHeight;
    
    // Create placeholder to prevent content jump
    var placeholder = document.createElement('div');
    placeholder.className = 'toolbar-placeholder';
    placeholder.style.height = toolbarHeight + 'px';
    toolbar.parentNode.insertBefore(placeholder, toolbar);
    
    // Store initial toolbar offset from document top
    var initialToolbarOffsetTop = placeholder.offsetTop;
    
    function handleScroll() {
      var editorTab = document.querySelector('[data-tab="editor"]');
      var isEditorActive = editorTab && editorTab.classList.contains('active');
      
      if (!isEditorActive) {
        toolbar.classList.remove('toolbar-fixed');
        placeholder.classList.remove('active');
        return;
      }
      
      // Get tabs element to know where to fix toolbar
      var tabs = document.querySelector('.tabs');
      var tabsBottom = tabs ? tabs.getBoundingClientRect().bottom : 40;
      
      // Check if placeholder top has scrolled above tabs bottom
      var placeholderTop = placeholder.getBoundingClientRect().top;
      
      if (placeholderTop <= tabsBottom) {
        toolbar.classList.add('toolbar-fixed');
        toolbar.style.top = tabsBottom + 'px';
        placeholder.classList.add('active');
      } else {
        toolbar.classList.remove('toolbar-fixed');
        toolbar.style.top = '';
        placeholder.classList.remove('active');
      }
    }
    
    window.addEventListener('scroll', handleScroll);
    handleScroll(); // Initial check
  }, 500);
}

// =============================================================================
// RULERS
// =============================================================================

var showRulers = false;

function toggleRulers() {
  showRulers = !showRulers;
  var btn = document.getElementById('ruler-toggle-btn');
  var rulerH = document.getElementById('ruler-h');
  var rulerV = document.getElementById('ruler-v');
  var rulerCorner = document.getElementById('ruler-corner');
  
  if (btn) btn.classList.toggle('active', showRulers);
  if (rulerH) rulerH.classList.toggle('show', showRulers);
  if (rulerV) rulerV.classList.toggle('show', showRulers);
  if (rulerCorner) rulerCorner.classList.toggle('show', showRulers);
  
  if (showRulers) {
    positionRulers();
  }
}

function positionRulers() {
  var rulerH = document.getElementById('ruler-h');
  var rulerV = document.getElementById('ruler-v');
  var rulerCorner = document.getElementById('ruler-corner');
  var rulerHMarks = document.getElementById('ruler-h-marks');
  var rulerVMarks = document.getElementById('ruler-v-marks');
  var workplace = document.querySelector('.jodit-workplace');
  var editorWrapper = document.querySelector('.editor-wrapper');
  
  if (!rulerH || !rulerV || !rulerCorner || !workplace || !editorWrapper) return;
  
  // Get workplace position relative to editor-wrapper (the positioned ancestor)
  var wpRect = workplace.getBoundingClientRect();
  var ewRect = editorWrapper.getBoundingClientRect();
  
  var wpLeft = wpRect.left - ewRect.left;
  var wpTop = wpRect.top - ewRect.top;
  var wpWidth = workplace.offsetWidth;
  var wpHeight = workplace.offsetHeight;
  
  var rulerH_height = 20;
  var rulerV_width = 25;
  
  // Place horizontal ruler just above .jodit-workplace
  rulerH.style.left = wpLeft + 'px';
  rulerH.style.top = (wpTop - rulerH_height) + 'px';
  rulerH.style.width = wpWidth + 'px';
  
  // A4: 210mm x 297mm - use same scale for both axes
  var pxPerCm = wpWidth / 21.0;
  var a4HeightPx = Math.round(pxPerCm * 29.7); // exact A4 height based on scale
  
  // Place vertical ruler to the left of .jodit-workplace (limited to A4 height)
  rulerV.style.left = (wpLeft - rulerV_width) + 'px';
  rulerV.style.top = wpTop + 'px';
  rulerV.style.height = a4HeightPx + 'px';
  
  // Place corner
  rulerCorner.style.left = (wpLeft - rulerV_width) + 'px';
  rulerCorner.style.top = (wpTop - rulerH_height) + 'px';
  
  // Horizontal ruler marks (0 to 21 cm)
  var hHtml = '';
  for (var i = 0; i <= 21; i++) {
    var pos = i * pxPerCm;
    var cls = (i % 10 === 0) ? 'cm10' : (i % 5 === 0) ? 'cm5' : '';
    hHtml += '<div class="ruler-mark ' + cls + '" style="left: ' + pos + 'px;">' + i + '</div>';
  }
  rulerHMarks.innerHTML = hHtml;
  
  // Vertical ruler marks (0 to 29.7 cm = 30 marks)
  var vHtml = '';
  for (var i = 0; i <= 30; i++) {
    var pos = i * pxPerCm;
    var cls = (i % 10 === 0) ? 'cm10' : (i % 5 === 0) ? 'cm5' : '';
    vHtml += '<div class="ruler-mark ' + cls + '" style="top: ' + pos + 'px;">' + i + '</div>';
  }
  rulerVMarks.innerHTML = vHtml;
}

// Update rulers on resize and scroll
window.addEventListener('resize', function() {
  if (showRulers) positionRulers();
  if (showPreviewRulers) positionPreviewRulers();
});

// =============================================================================
// PREVIEW RULERS
// =============================================================================

var showPreviewRulers = false;

function togglePreviewRulers() {
  showPreviewRulers = !showPreviewRulers;
  var btn = document.getElementById('preview-ruler-toggle-btn');
  var rulerH = document.getElementById('preview-ruler-h');
  var rulerV = document.getElementById('preview-ruler-v');
  var rulerCorner = document.getElementById('preview-ruler-corner');
  
  console.log('togglePreviewRulers:', showPreviewRulers, rulerH, rulerV, rulerCorner);
  
  if (btn) btn.classList.toggle('active', showPreviewRulers);
  
  var disp = showPreviewRulers ? 'block' : 'none';
  if (rulerH) { rulerH.style.display = disp; rulerH.style.position = 'absolute'; rulerH.style.zIndex = '5'; }
  if (rulerV) { rulerV.style.display = disp; rulerV.style.position = 'absolute'; rulerV.style.zIndex = '5'; }
  if (rulerCorner) { rulerCorner.style.display = disp; rulerCorner.style.position = 'absolute'; rulerCorner.style.zIndex = '5'; }
  
  if (showPreviewRulers) {
    setTimeout(positionPreviewRulers, 100);
  }
}

function positionPreviewRulers() {
  var rulerH = document.getElementById('preview-ruler-h');
  var rulerV = document.getElementById('preview-ruler-v');
  var rulerCorner = document.getElementById('preview-ruler-corner');
  var rulerHMarks = document.getElementById('preview-ruler-h-marks');
  var rulerVMarks = document.getElementById('preview-ruler-v-marks');
  var previewPage = document.querySelector('#preview-pages-wrapper .preview-page');
  var wrapper = document.getElementById('preview-pages-wrapper');
  
  console.log('positionPreviewRulers - page:', previewPage, 'wrapper:', wrapper);
  if (!rulerH || !rulerV || !rulerCorner || !previewPage || !wrapper) {
    console.log('Missing elements:', !rulerH, !rulerV, !rulerCorner, !previewPage, !wrapper);
    return;
  }
  
  // Get preview-page position relative to wrapper
  var pageRect = previewPage.getBoundingClientRect();
  var wrapperRect = wrapper.getBoundingClientRect();
  
  // Account for wrapper scroll
  var pageLeft = pageRect.left - wrapperRect.left + wrapper.scrollLeft;
  var pageTop = pageRect.top - wrapperRect.top + wrapper.scrollTop;
  var pageWidth = previewPage.offsetWidth;
  var pageHeight = previewPage.offsetHeight;
  
  console.log('Preview ruler positions - left:', pageLeft, 'top:', pageTop, 'w:', pageWidth, 'h:', pageHeight);
  
  var rulerH_height = 20;
  var rulerV_width = 25;
  
  // Place horizontal ruler just above the preview page
  rulerH.style.left = pageLeft + 'px';
  rulerH.style.top = (pageTop - rulerH_height) + 'px';
  rulerH.style.width = pageWidth + 'px';
  rulerH.style.background = '#f8fafc';
  
  // A4: 210mm x 297mm - use same scale for both axes
  var pxPerCm = pageWidth / 21.0;
  var a4HeightPx = Math.round(pxPerCm * 29.7); // exact A4 height based on scale
  
  // Place vertical ruler to the left of the preview page (limited to A4 height)
  rulerV.style.left = (pageLeft - rulerV_width) + 'px';
  rulerV.style.top = pageTop + 'px';
  rulerV.style.height = a4HeightPx + 'px';
  rulerV.style.background = '#f8fafc';
  
  // Place corner
  rulerCorner.style.left = (pageLeft - rulerV_width) + 'px';
  rulerCorner.style.top = (pageTop - rulerH_height) + 'px';
  rulerCorner.style.background = '#e2e8f0';
  
  // Horizontal ruler marks (0 to 21 cm)
  var hHtml = '';
  for (var i = 0; i <= 21; i++) {
    var pos = i * pxPerCm;
    var cls = (i % 10 === 0) ? 'cm10' : (i % 5 === 0) ? 'cm5' : '';
    hHtml += '<div class="ruler-mark ' + cls + '" style="left: ' + pos + 'px;">' + i + '</div>';
  }
  rulerHMarks.innerHTML = hHtml;
  
  // Vertical ruler marks (0 to 30 cm, A4 = 29.7cm)
  var vHtml = '';
  for (var i = 0; i <= 30; i++) {
    var pos = i * pxPerCm;
    var cls = (i % 10 === 0) ? 'cm10' : (i % 5 === 0) ? 'cm5' : '';
    vHtml += '<div class="ruler-mark ' + cls + '" style="top: ' + pos + 'px;">' + i + '</div>';
  }
  rulerVMarks.innerHTML = vHtml;
}

// =============================================================================
// TEMPLATE PANEL TOGGLE
// =============================================================================

function toggleTemplatePanel() {
  var panel = document.getElementById('template-manager-panel');
  var icon = document.getElementById('template-toggle-icon');
  
  if (panel.classList.contains('collapsed')) {
    panel.classList.remove('collapsed');
    icon.classList.remove('collapsed');
    // Adjust padding-bottom of editor
    document.querySelector('#tab-editor .main').style.paddingBottom = '130px';
  } else {
    panel.classList.add('collapsed');
    icon.classList.add('collapsed');
    // Reduce padding-bottom when collapsed
    document.querySelector('#tab-editor .main').style.paddingBottom = '60px';
  }
}

function getHelpGuideEN() {
  return `
    <style>
      .help-section { margin-bottom: 20px; }
      .help-section h4 { color: #7c3aed; margin-bottom: 8px; font-size: 14px; border-bottom: 1px solid #e2e8f0; padding-bottom: 4px; }
      .help-table { width: 100%; border-collapse: collapse; margin: 10px 0; font-size: 12px; }
      .help-table th { background: #f1f5f9; text-align: left; padding: 8px; border: 1px solid #e2e8f0; }
      .help-table td { padding: 8px; border: 1px solid #e2e8f0; }
      .help-table code { background: #fef3c7; padding: 2px 6px; border-radius: 3px; font-family: monospace; }
      .help-tip { background: #f0fdf4; border: 1px solid #86efac; border-radius: 6px; padding: 10px; margin: 10px 0; font-size: 12px; }
      .help-tip strong { color: #166534; }
    </style>
    
    <div class="help-section">
      <h4>🚀 Quick Start</h4>
      <ol style="margin-left: 20px;">
        <li>Select a <strong>source table</strong> from the dropdown</li>
        <li>Create your document in the <strong>editor</strong> (or import a Word file)</li>
        <li>Click on <strong>variables</strong> to insert them into the document</li>
        <li>Go to <strong>Preview</strong> to see the result with real data</li>
        <li>Go to <strong>Generate PDF</strong> to export</li>
      </ol>
    </div>
    
    <div class="help-section">
      <h4>📝 Simple Variables</h4>
      <table class="help-table">
        <tr><th>Syntax</th><th>Description</th><th>Example</th></tr>
        <tr><td><code>{{ColumnName}}</code></td><td>Display the column value</td><td><code>{{Name}}</code> → "Martin"</td></tr>
        <tr><td><code>{{Date}}</code></td><td>Dates are automatically formatted</td><td><code>{{OrderDate}}</code> → "02/15/2026"</td></tr>
        <tr><td><code>{{Boolean}}</code></td><td>Displayed according to chosen format (Yes/No or ☑/☐)</td><td><code>{{Active}}</code> → "Yes"</td></tr>
      </table>
    </div>
    
    <div class="help-section">
      <h4>🖼️ Dynamic Images</h4>
      <table class="help-table">
        <tr><th>Syntax</th><th>Description</th></tr>
        <tr><td><code>{{IMG:ColumnName}}</code></td><td>Display an image from the URL stored in the column</td></tr>
        <tr><td><code>{{IMG:ColumnName:150}}</code></td><td>Display the image with a width of 150 pixels</td></tr>
      </table>
      <div class="help-tip">
        <strong>💡 Supported formats:</strong> Web URLs (https://...), Grist Attachments, relative paths with base URL (configured in PDF options)
      </div>
    </div>
    
    <div class="help-section">
      <h4>🔄 Loops (repeat data)</h4>
      <table class="help-table">
        <tr><th>Syntax</th><th>Description</th></tr>
        <tr><td><code>{{#each}}...{{/each}}</code></td><td>Loop over all rows in the table</td></tr>
        <tr><td><code>{{#each Column=Value}}...{{/each}}</code></td><td>Filtered loop (e.g., <code>{{#each Status=Active}}</code>)</td></tr>
        <tr><td><code>{{#each @Table.RefColumn}}...{{/each}}</code></td><td>Loop on a linked table (e.g., <code>{{#each @Orders.Customer}}</code>)</td></tr>
      </table>
      <div class="help-tip">
        <strong>💡 Table with loop example:</strong><br>
        Create a table, put <code>{{#each}}</code> in the first cell of the data row, 
        variables <code>{{Column}}</code> in other cells, and <code>{{/each}}</code> in the last cell.
      </div>
    </div>
    
    <div class="help-section">
      <h4>📊 Table Buttons</h4>
      <table class="help-table">
        <tr><th>Button</th><th>Function</th></tr>
        <tr><td><strong>table</strong></td><td>Create a standard table</td></tr>
        <tr><td><strong>tablelayout</strong></td><td>Layout (2 columns, 3 columns, sidebar) to arrange content side by side</td></tr>
        <tr><td><strong>nestedtable</strong></td><td>Insert a table inside a cell</td></tr>
        <tr><td><strong>tableborder</strong></td><td>Customize borders for the entire table (color, thickness, visibility)</td></tr>
        <tr><td><strong>cellborder</strong></td><td>Customize borders for a cell (color, thickness, sides)</td></tr>
        <tr><td><strong>columnwidth</strong></td><td>Set a fixed width for a column (in px or %)</td></tr>
      </table>
    </div>
    
    <div class="help-section">
      <h4>🎨 Formatting Buttons</h4>
      <table class="help-table">
        <tr><th>Button</th><th>Function</th></tr>
        <tr><td><strong>verticaltext</strong></td><td>Orient text vertically in a cell</td></tr>
        <tr><td><strong>pagebreak</strong></td><td>Insert a page break for PDF</td></tr>
        <tr><td><strong>insertparagraph</strong></td><td>Add a paragraph after a table (useful when cursor is stuck)</td></tr>
      </table>
    </div>
    
    <div class="help-section">
      <h4>📄 PDF Generation</h4>
      <table class="help-table">
        <tr><th>Option</th><th>Description</th></tr>
        <tr><td><strong>Format</strong></td><td>A4 or Letter</td></tr>
        <tr><td><strong>Mode</strong></td><td>Single PDF with all records, or current record only</td></tr>
        <tr><td><strong>Filename</strong></td><td>You can use variables: <code>Invoice_{{Name}}.pdf</code></td></tr>
        <tr><td><strong>Image base URL</strong></td><td>For relative paths (e.g., photo.jpg → URL/photo.jpg)</td></tr>
      </table>
    </div>
    
    <div class="help-section">
      <h4>💾 Saving</h4>
      <p>The template is automatically saved in the browser's local storage, per table. 
      You can also use the "Save template" button to force save.</p>
    </div>
  `;
}
