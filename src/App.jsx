import { useState, useEffect, useMemo } from 'react';
import { db } from './firebase';
import { collection, getDocs, addDoc, updateDoc, deleteDoc, doc, onSnapshot, orderBy, query, limit, where } from 'firebase/firestore';
import html2canvas from 'html2canvas';
import * as XLSX from 'xlsx';



const CATEGORIES = ['Aide internationale', 'Catholique', 'Médical et secourisme', 'Enfance', 'Social', 'Protection animale'];

const INITIAL_ASSOCIATIONS = [
  { id: 1, userId: 1, nom: 'CCFD-Terre Solidaire', categorie: 'Aide internationale', typeCollecte: 'fin_annee', collecte2024: 1534669, dons2024: 7600, collecte2025: 1589091, dons2025: 8073 },
  { id: 2, userId: 1, nom: 'CFRT', categorie: 'Catholique', typeCollecte: 'fin_annee', collecte2024: 895711, dons2024: 8453, collecte2025: 953338, dons2025: 8585 },
  { id: 3, userId: 1, nom: 'SNSM', categorie: 'Médical et secourisme', typeCollecte: 'fin_annee', collecte2024: 3664329, dons2024: 26760, collecte2025: 4144797, dons2025: 29966 },
  { id: 4, userId: 1, nom: 'FAE', categorie: 'Enfance', typeCollecte: 'fin_annee', collecte2024: 493540, dons2024: 3260, collecte2025: 660057, dons2025: 3949 },
  { id: 5, userId: 1, nom: 'La CDE', categorie: 'Enfance', typeCollecte: 'fin_annee', collecte2024: 778721, dons2024: 6570, collecte2025: 848070, dons2025: 6712 },
  { id: 6, userId: 1, nom: 'ICM', categorie: 'Médical et secourisme', typeCollecte: 'fin_annee', collecte2024: 1623665, dons2024: 10465, collecte2025: 1911369, dons2025: 12996 },
  { id: 7, userId: 1, nom: 'Fondation HCL', categorie: 'Médical et secourisme', typeCollecte: 'fin_annee', collecte2024: 148663, dons2024: 933, collecte2025: 133555, dons2025: 937 },
  { id: 8, userId: 1, nom: 'AP-HP', categorie: 'Médical et secourisme', typeCollecte: 'fin_annee', collecte2024: 434552, dons2024: 2089, collecte2025: 533389, dons2025: 2554 },
  { id: 9, userId: 1, nom: 'FRM', categorie: 'Médical et secourisme', typeCollecte: 'fin_annee', collecte2024: 3123446, dons2024: 23691, collecte2025: 3838846, dons2025: 29705 },
  { id: 10, userId: 1, nom: 'FPARKINSON', categorie: 'Médical et secourisme', typeCollecte: 'fin_annee', collecte2024: 335707, dons2024: 2097, collecte2025: 400035, dons2025: 2491 },
  { id: 11, userId: 1, nom: 'IPL', categorie: 'Médical et secourisme', typeCollecte: 'fin_annee', collecte2024: 371897, dons2024: 2760, collecte2025: 407676, dons2025: 3000 },
  { id: 12, userId: 1, nom: 'Sidaction', categorie: 'Médical et secourisme', typeCollecte: 'fin_annee', collecte2024: 1057080, dons2024: 10106, collecte2025: 1221651, dons2025: 11835 },
  { id: 13, userId: 1, nom: 'OMF', categorie: 'Social', typeCollecte: 'fin_annee', collecte2024: 1053265, dons2024: 5697, collecte2025: 1113895, dons2025: 5767 },
  { id: 14, userId: 1, nom: 'Cimade', categorie: 'Social', typeCollecte: 'fin_annee', collecte2024: 873456, dons2024: 4825, collecte2025: 1020613, dons2025: 5586 },
  { id: 15, userId: 1, nom: 'AVH', categorie: 'Social', typeCollecte: 'fin_annee', collecte2024: 295521, dons2024: 2594, collecte2025: 314202, dons2025: 2853 },
  { id: 16, userId: 1, nom: "L'Îlot", categorie: 'Social', typeCollecte: 'fin_annee', collecte2024: 159504, dons2024: 1028, collecte2025: 189321, dons2025: 1152 },
  { id: 17, userId: 1, nom: 'FFBA', categorie: 'Social', typeCollecte: 'fin_annee', collecte2024: 1634109, dons2024: 9232, collecte2025: 2002925, dons2025: 11284 },
  { id: 18, userId: 1, nom: 'Agir pour le Coeur des Femmes', categorie: 'Médical et secourisme', typeCollecte: 'fin_annee', collecte2024: 46882, dons2024: 319, collecte2025: 92311, dons2025: 631 },
  { id: 19, userId: 1, nom: 'SOS Méditerranée', categorie: 'Aide internationale', typeCollecte: 'fin_annee', collecte2024: 248110, dons2024: 1363, collecte2025: 363815, dons2025: 2229 },
];

const formatMontant = (montant) => {
  return new Intl.NumberFormat('fr-FR').format(montant) + ' €';
};
const formatMontantShort = (montant) => {
  if (montant >= 1000000) return (Math.floor(montant / 10000) / 100).toFixed(2) + ' M€';
  if (montant >= 1000) return Math.floor(montant / 1000).toLocaleString('fr-FR') + ' K€';
  return montant.toLocaleString('fr-FR') + ' €';
};
const formatNumber = (num) => new Intl.NumberFormat('fr-FR').format(num);
const calcEvolution = (ancien, nouveau) => { if (ancien === 0) return 0; return ((nouveau - ancien) / ancien * 100).toFixed(1); };

// Fonction pour bloquer les lettres dans les inputs numériques
const onlyNumbers = (e) => {
  // Autorise les touches de contrôle
  const allowedKeys = ['Backspace', 'Delete', 'Tab', 'Escape', 'Enter', 'ArrowLeft', 'ArrowRight', 'ArrowUp', 'ArrowDown', 'Home', 'End'];
  if (allowedKeys.includes(e.key)) return;
  
  // Autorise Ctrl+A, Ctrl+C, Ctrl+V, Ctrl+X
  if ((e.ctrlKey || e.metaKey) && ['a', 'c', 'v', 'x'].includes(e.key.toLowerCase())) return;
  
  // Autorise les chiffres (0-9)
  if (/^[0-9]$/.test(e.key)) return;
  
  // Bloque tout le reste
  e.preventDefault();
};

function App() {
  const [currentUser, setCurrentUser] = useState(null);
  const [email, setEmail] = useState('');
  const [password, setPassword] = useState('');
  const [loginError, setLoginError] = useState('');
  const [associations, setAssociations] = useState(() => {
    const saved = localStorage.getItem('benchmark_associations');
    return saved ? JSON.parse(saved) : INITIAL_ASSOCIATIONS;
  });
  const [activeTab, setActiveTab] = useState('graphiques');
  const [editingAssoc, setEditingAssoc] = useState(null);
  const [showForm, setShowForm] = useState(false);
  const [filterCategorie, setFilterCategorie] = useState('all');
  const [searchClient, setSearchClient] = useState('');
  const [evolComparison, setEvolComparison] = useState({}); // { 'clientId_campagneType': { from: '2023', to: '2024' } }
  const [showUpdateConfirm, setShowUpdateConfirm] = useState(false); // Modal confirmation mise à jour
  const [updateConfirmData, setUpdateConfirmData] = useState(null); // Données pour la confirmation
  const [deleteId, setDeleteId] = useState(null);
  const [deleteClientId, setDeleteClientId] = useState(null);
  const [deleteClientName, setDeleteClientName] = useState('');
  const [graphFilterType, setGraphFilterType] = useState('');
  const [graphFilterMontant, setGraphFilterMontant] = useState('');
  const [positionClientId, setPositionClientId] = useState(''); // Client sélectionné pour positionnement
  const [dashboardStep, setDashboardStep] = useState(1); // 1: choix client, 2: choix campagne, 3: dashboard
  const [projectionStep, setProjectionStep] = useState(1); // 1: choix client, 2: choix campagne, 3: résultats
  const [projectionType, setProjectionType] = useState('');
  const [projectionClientId, setProjectionClientId] = useState('');
  const [showAccessDenied, setShowAccessDenied] = useState(false);
  const [projectionLaunched, setProjectionLaunched] = useState(false);
  const [projectionLoading, setProjectionLoading] = useState(false);
  const [benchmarkAssocId, setBenchmarkAssocId] = useState('');
  const [benchmarkStep, setBenchmarkStep] = useState(1);
  const [benchmarkType, setBenchmarkType] = useState('fin_annee');
  const [benchmarkMontant, setBenchmarkMontant] = useState('all');
  const [presentationMode, setPresentationMode] = useState(false);
  const [presentationLight, setPresentationLight] = useState(false);
  const [presentationClient, setPresentationClient] = useState('');
  
  // Import Benchmark states
  const [importImage, setImportImage] = useState(null);
  const [importImagePreview, setImportImagePreview] = useState(null);
  const [importLoading, setImportLoading] = useState(false);
  const [importError, setImportError] = useState('');
  const [importedData, setImportedData] = useState(null);
  const [importStep, setImportStep] = useState(1); // 1: upload/choix, 2: review, 3: benchmark

  // Ajouter des stats states
  const [addStatsStep, setAddStatsStep] = useState(1); // 1: choix campagne, 2: choix période, 3: choix méthode, 4: saisie/review
  const [addStatsCampagne, setAddStatsCampagne] = useState('');
  const [addStatsPeriode, setAddStatsPeriode] = useState('2025'); // '2025', '2024', '2023', '2022'
  const [addStatsExtraYears, setAddStatsExtraYears] = useState([]); // années supplémentaires cochées
  const [addStatsMode, setAddStatsMode] = useState(''); // 'image' ou 'manual'
  const [addStatsNom, setAddStatsNom] = useState('');
  const [addStatsSecteur, setAddStatsSecteur] = useState(CATEGORIES[0]);
  const [addStatsCollecte2024, setAddStatsCollecte2024] = useState('');
  const [addStatsCollecte2025, setAddStatsCollecte2025] = useState('');
  const [addStatsDons2024, setAddStatsDons2024] = useState('');
  const [addStatsDons2025, setAddStatsDons2025] = useState('');
  const [addStatsCollecte2023, setAddStatsCollecte2023] = useState('');
  const [addStatsCollecte2022, setAddStatsCollecte2022] = useState('');
  const [addStatsCollecte2021, setAddStatsCollecte2021] = useState('');
  const [addStatsCollecte2020, setAddStatsCollecte2020] = useState('');
  const [addStatsDons2023, setAddStatsDons2023] = useState('');
  const [addStatsDons2022, setAddStatsDons2022] = useState('');
  const [addStatsDons2021, setAddStatsDons2021] = useState('');
  const [addStatsDons2020, setAddStatsDons2020] = useState('');
  const [addStatsSaving, setAddStatsSaving] = useState(false);
  const [addStatsShowConfirm, setAddStatsShowConfirm] = useState(false);
  const [addStatsConfirmName, setAddStatsConfirmName] = useState('');
  const [addStatsPendingData, setAddStatsPendingData] = useState(null);
  const [addStatsImage, setAddStatsImage] = useState(null);
  const [addStatsImagePreview, setAddStatsImagePreview] = useState(null);
  const [addStatsLoading, setAddStatsLoading] = useState(false);
  const [addStatsError, setAddStatsError] = useState('');
  const [addStatsExtractedData, setAddStatsExtractedData] = useState(null);
  const [addStatsTimer, setAddStatsTimer] = useState(0);
  const [addStatsNbAssos, setAddStatsNbAssos] = useState(1);
  const [addStatsMultiData, setAddStatsMultiData] = useState([]);
  const [addStatsExcelFile, setAddStatsExcelFile] = useState(null);
  const [addStatsExcelData, setAddStatsExcelData] = useState(null);
  const [addStatsExcelLoading, setAddStatsExcelLoading] = useState(false);
  const [importMode, setImportMode] = useState(null); // 'image' ou 'manual'
  const [nbAssos, setNbAssos] = useState(1);
  const [multiAssosData, setMultiAssosData] = useState([]);
  const [analyzeTimer, setAnalyzeTimer] = useState(0);
  const [importBenchmarkType, setImportBenchmarkType] = useState(''); // 'ifi', 'fa', 'annuelle'
  
  // Historique des benchmarks (Firebase)
  const [benchmarkHistory, setBenchmarkHistory] = useState([]);
  const [benchmarkLoading, setBenchmarkLoading] = useState(true);
  const [showBenchmarkDetail, setShowBenchmarkDetail] = useState(null);
  
  // Associations enrichies depuis Firebase (données benchmark)
  const [firebaseAssociations, setFirebaseAssociations] = useState([]);
  const [firebaseAssosLoading, setFirebaseAssosLoading] = useState(true);
  
  // Popup de confirmation pour nouvelles associations
  const [pendingNewAssos, setPendingNewAssos] = useState([]); // [{originalName, correctedName, data, index}]
  const [showNewAssoConfirm, setShowNewAssoConfirm] = useState(false);
  const [currentPendingIndex, setCurrentPendingIndex] = useState(0);
  const [editingNewAssoName, setEditingNewAssoName] = useState('');

  // Modals personnalisés pour remplacer alert/confirm
  const [customModal, setCustomModal] = useState({ show: false, type: 'success', title: '', message: '', details: [], onConfirm: null, onCancel: null });
  
  // State pour les erreurs de validation (champs en rouge)
  const [validationErrors, setValidationErrors] = useState({});
  
  // Fonction pour afficher un modal de succès
  const showSuccessModal = (title, message) => {
    setCustomModal({ show: true, type: 'success', title, message, details: [], onConfirm: () => setCustomModal(m => ({...m, show: false})), onCancel: null });
  };
  
  // Fonction pour afficher un modal d'erreur (avec détails optionnels)
  const showErrorModal = (title, message, details = []) => {
    setCustomModal({ show: true, type: 'error', title, message, details, onConfirm: () => setCustomModal(m => ({...m, show: false})), onCancel: null });
  };
  
  // Fonction pour afficher un modal de confirmation
  const showConfirmModal = (title, message, details, onConfirm) => {
    setCustomModal({ show: true, type: 'warning', title, message, details, onConfirm: () => { setCustomModal(m => ({...m, show: false})); onConfirm(); }, onCancel: () => setCustomModal(m => ({...m, show: false})) });
  };

  // Charger les benchmarks depuis Firebase au démarrage
  useEffect(() => {
    const q = query(collection(db, 'benchmarks'), orderBy('date', 'desc'), limit(50));
    const unsubscribe = onSnapshot(q, (snapshot) => {
        const benchmarks = snapshot.docs.map(d => ({
          id: d.id,
          ...d.data()
        }));
        setBenchmarkHistory(benchmarks);
        setBenchmarkLoading(false);
      }, (error) => {
        console.error('Erreur Firebase:', error);
        setBenchmarkLoading(false);
      });
    return () => unsubscribe();
  }, []);

  // Charger les associations enrichies depuis Firebase
  useEffect(() => {
    const q = query(collection(db, 'associations_data'), orderBy('nom'));
    const unsubscribe = onSnapshot(q, (snapshot) => {
        const assos = snapshot.docs.map(d => ({
          id: d.id,
          ...d.data()
        }));
        setFirebaseAssociations(assos);
        setFirebaseAssosLoading(false);
      }, (error) => {
        console.error('Erreur Firebase associations:', error);
        setFirebaseAssosLoading(false);
      });
    return () => unsubscribe();
  }, []);


  // Transformer les données Firebase en format plat pour le dashboard
  const dashboardAssociations = useMemo(() => {
    const result = [];
    firebaseAssociations.forEach(asso => {
      const campagnes = asso.campagnes || {};
      Object.entries(campagnes).forEach(([type, data]) => {
        const mappedType = type === 'fa' ? 'fin_annee' : type;
        result.push({
          id: `${asso.id}-${type}`,
          visibleId: asso.id,
          nom: asso.nom,
          categorie: asso.secteur,
          typeCollecte: mappedType,
          collecte2024: data.collecte2024 || 0,
          collecte2025: data.collecte2025 || 0,
          dons2024: data.dons2024 || 0,
          dons2025: data.dons2025 || 0
        });
      });
    });
    return result;
  }, [firebaseAssociations]);
  
  const [formNom, setFormNom] = useState('');
  const [formCategorie, setFormCategorie] = useState(CATEGORIES[0]);
  const [formTypeCollecte, setFormTypeCollecte] = useState('');
  const [formCollecte2024, setFormCollecte2024] = useState('');
  const [formDons2024, setFormDons2024] = useState('');
  const [formCollecte2025, setFormCollecte2025] = useState('');
  const [formDons2025, setFormDons2025] = useState('');

  useEffect(() => {
    localStorage.setItem('benchmark_associations', JSON.stringify(associations));
  }, [associations]);

  const resetData = () => {
    if (confirm('Réinitialiser toutes les données ? Vous retrouverez les 18 associations de base.')) {
      localStorage.removeItem('benchmark_associations');
      setAssociations(INITIAL_ASSOCIATIONS);
    }
  };

  // Timer pour l'analyse
  useEffect(() => {
    let interval;
    if (importLoading) {
      setAnalyzeTimer(0);
      interval = setInterval(() => {
        setAnalyzeTimer(t => t + 1);
      }, 1000);
    }
    return () => clearInterval(interval);
  }, [importLoading]);

  // Fonction d'analyse d'image avec Claude Vision
  const analyzeImage = async () => {
    if (!importImage) return;
    setImportLoading(true);
    setImportError('');
    setAnalyzeTimer(0);
    
    try {
      const response = await fetch('https://misty-tooth-478d.sallitucludo.workers.dev', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          model: 'claude-sonnet-4-20250514',
          max_tokens: 4000,
          messages: [{
            role: 'user',
            content: [
              {
                type: 'image',
                source: { type: 'base64', media_type: importImage.type, data: importImage.base64 }
              },
              {
                type: 'text',
                text: `Analyse ce tableau de données de collecte/fundraising. 

IMPORTANT: Ce tableau contient PLUSIEURS associations/clients. Extrais TOUTES les lignes qui ont des données valides (ignore les lignes avec #DIV/0! ou sans données).

Retourne un tableau JSON avec TOUTES les associations trouvées. Format STRICT (sans markdown, sans backticks, juste le JSON):

[
  {
    "nom": "nom du client",
    "secteur": "secteur/catégorie (ex: Medical & medical -> Médical et secourisme, Social, Aide internationale, Enfance, Protection animale, Catholique)",
    "collecte2024": nombre entier (colonne Collecte brute HT 2024, sans espaces ni €),
    "collecte2025": nombre entier (colonne Collecte brute HT 2025),
    "dons2024": nombre entier (colonne Nbre de dons 2024),
    "dons2025": nombre entier (colonne Nbre de dons 2025)
  }
]

Règles:
- Ignore les lignes avec #DIV/0! ou sans montants valides
- Convertis les montants en nombres entiers (1 534 669,00 € -> 1534669)
- Convertis les secteurs en français standard
- Retourne UNIQUEMENT le tableau JSON, rien d'autre`
              }
            ]
          }]
        })
      });
      
      const data = await response.json();
      
      if (data.error) {
        throw new Error(data.error.message || 'Erreur API');
      }
      
      const text = data.content?.[0]?.text || '';
      console.log('Réponse API:', text);
      
      // Parse le JSON
      const cleanJson = text.replace(/```json|```/g, '').trim();
      const parsed = JSON.parse(cleanJson);
      
      // Si c'est un tableau (multi-assos)
      if (Array.isArray(parsed) && parsed.length > 0) {
        const assosData = parsed.map((a, i) => ({
          id: i,
          nom: a.nom || `Association ${i+1}`,
          secteur: a.secteur || 'Social',
          collecte2024: String(a.collecte2024 || 0),
          collecte2025: String(a.collecte2025 || 0),
          dons2024: String(a.dons2024 || 0),
          dons2025: String(a.dons2025 || 0)
        }));
        setMultiAssosData(assosData);
        setImportMode('manual'); // On utilise le mode manual pour afficher le formulaire de vérification
        setImportStep(3);
      } else {
        // Si c'est un objet simple (1 asso)
        setImportedData({
          nom: parsed.nom || 'Mon association',
          categorie: parsed.secteur || parsed.categorie || 'Social',
          collecte2024: parsed.collecte2024 || 0,
          collecte2025: parsed.collecte2025 || 0,
          dons2024: parsed.dons2024 || 0,
          dons2025: parsed.dons2025 || 0
        });
        setImportMode('image');
        setImportStep(3);
      }
    } catch (err) {
      console.error('Erreur analyse:', err);
      setImportError('Erreur lors de l\'analyse: ' + err.message + '. Vérifiez l\'image ou utilisez la saisie manuelle.');
    }
    setImportLoading(false);
  };

  // Fonction d'analyse d'image pour "Ajouter des stats" - Détecte TOUTES les années
  const analyzeAddStatsImage = async () => {
    if (!addStatsImagePreview) return;
    setAddStatsLoading(true);
    setAddStatsError('');
    
    try {
      // Convertir l'image preview en base64
      const base64Data = addStatsImagePreview.split(',')[1];
      const mimeType = addStatsImagePreview.split(';')[0].split(':')[1];
      
      const response = await fetch('https://misty-tooth-478d.sallitucludo.workers.dev', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          model: 'claude-sonnet-4-20250514',
          max_tokens: 4000,
          messages: [{
            role: 'user',
            content: [
              {
                type: 'image',
                source: { type: 'base64', media_type: mimeType, data: base64Data }
              },
              {
                type: 'text',
                text: `Analyse ce tableau de données de collecte/fundraising.

IMPORTANT: Extrais TOUTES les données que tu trouves pour TOUTES les années présentes (2020, 2021, 2022, 2023, 2024, 2025, etc.).

Retourne un tableau JSON avec les données trouvées. Format STRICT (sans markdown, sans backticks, juste le JSON):

[
  {
    "nom": "nom du client/association",
    "secteur": "secteur en français (Social, Médical, Protection animale, Enfance, Aide internationale, Catholique, etc.)",
    "collecte2020": nombre ou null si pas trouvé,
    "dons2020": nombre ou null si pas trouvé,
    "collecte2021": nombre ou null si pas trouvé,
    "dons2021": nombre ou null si pas trouvé,
    "collecte2022": nombre ou null si pas trouvé,
    "dons2022": nombre ou null si pas trouvé,
    "collecte2023": nombre ou null si pas trouvé,
    "dons2023": nombre ou null si pas trouvé,
    "collecte2024": nombre ou null si pas trouvé,
    "dons2024": nombre ou null si pas trouvé,
    "collecte2025": nombre ou null si pas trouvé,
    "dons2025": nombre ou null si pas trouvé
  }
]

Règles:
- Extrais TOUS les clients/associations visibles
- Pour chaque client, extrais TOUTES les années présentes dans le tableau
- Convertis les montants en nombres entiers (1 534 669,00 € -> 1534669)
- Si une donnée n'est pas présente, mets null
- Ignore les lignes avec #DIV/0! ou erreurs
- Retourne UNIQUEMENT le tableau JSON, rien d'autre`
              }
            ]
          }]
        })
      });
      
      const data = await response.json();
      
      if (data.error) {
        throw new Error(data.error.message || 'Erreur API');
      }
      
      const text = data.content?.[0]?.text || '';
      console.log('Réponse API AddStats:', text);
      
      // Parse le JSON
      const cleanJson = text.replace(/```json|```/g, '').trim();
      const parsed = JSON.parse(cleanJson);
      
      if (Array.isArray(parsed) && parsed.length > 0) {
        // Détecter les années qui ont des données
        const yearsWithData = new Set();
        parsed.forEach(item => {
          ['2020', '2021', '2022', '2023', '2024', '2025'].forEach(year => {
            if (item[`collecte${year}`] !== null && item[`collecte${year}`] !== undefined) {
              yearsWithData.add(year);
            }
          });
        });
        
        // Activer automatiquement les checkboxes pour les années trouvées
        const extraYears = [];
        yearsWithData.forEach(year => {
          if (year !== addStatsPeriode) {
            extraYears.push(year);
          }
        });
        setAddStatsExtraYears(extraYears);
        
        // Mapper les données
        const assosData = parsed.map((a, i) => ({
          id: i,
          nom: a.nom || `Client ${i+1}`,
          secteur: a.secteur || 'Social',
          clientId: '', // À sélectionner
          isNewClient: false,
          collecte2020: a.collecte2020 ? String(a.collecte2020) : '',
          dons2020: a.dons2020 ? String(a.dons2020) : '',
          collecte2021: a.collecte2021 ? String(a.collecte2021) : '',
          dons2021: a.dons2021 ? String(a.dons2021) : '',
          collecte2022: a.collecte2022 ? String(a.collecte2022) : '',
          dons2022: a.dons2022 ? String(a.dons2022) : '',
          collecte2023: a.collecte2023 ? String(a.collecte2023) : '',
          dons2023: a.dons2023 ? String(a.dons2023) : '',
          collecte2024: a.collecte2024 ? String(a.collecte2024) : '',
          dons2024: a.dons2024 ? String(a.dons2024) : '',
          collecte2025: a.collecte2025 ? String(a.collecte2025) : '',
          dons2025: a.dons2025 ? String(a.dons2025) : ''
        }));
        
        // Essayer de matcher avec les clients existants
        assosData.forEach(asso => {
          const matchedClient = firebaseAssociations.find(fa => 
            fa.nom.toLowerCase().includes(asso.nom.toLowerCase()) || 
            asso.nom.toLowerCase().includes(fa.nom.toLowerCase())
          );
          if (matchedClient) {
            asso.clientId = matchedClient.id;
            asso.nom = matchedClient.nom;
            asso.secteur = matchedClient.secteur;
          }
        });
        
        setAddStatsMultiData(assosData);
        setAddStatsMode('image');
        setAddStatsStep(4);
        
        // Afficher un message de succès
        const yearsFound = Array.from(yearsWithData).sort().join(', ');
        console.log(`✅ ${assosData.length} client(s) extrait(s) - Années détectées: ${yearsFound}`);
      } else {
        // Aucune donnée trouvée - passer à l'étape 4 avec formulaire vide
        console.log('Aucune donnée extraite, passage en mode manuel');
        setAddStatsMultiData([]);
        setAddStatsMode('image');
        setAddStatsStep(4);
      }
    } catch (err) {
      console.error('Erreur analyse AddStats:', err);
      setAddStatsError('Erreur lors de l\'analyse: ' + err.message + ' - Vous pouvez saisir manuellement');
      // Passer quand même à l'étape 4 pour permettre la saisie manuelle
      setAddStatsMultiData([]);
      setAddStatsMode('image');
      setAddStatsStep(4);
    }
    setAddStatsLoading(false);
  };

  // Fonction pour analyser un fichier Excel avec l'IA
  const analyzeExcelFile = async (file) => {
    setAddStatsExcelLoading(true);
    setAddStatsError('');
    
    try {
      const data = await file.arrayBuffer();
      const workbook = XLSX.read(data);
      const sheetName = workbook.SheetNames[0];
      const worksheet = workbook.Sheets[sheetName];
      const jsonData = XLSX.utils.sheet_to_json(worksheet, { header: 1 });
      
      if (jsonData.length < 2) {
        throw new Error('Le fichier Excel semble vide ou mal formaté');
      }
      
      // Convertir les données Excel en texte pour l'IA
      const excelText = jsonData.map(row => row.join(' | ')).join('\n');
      
      // Envoyer à l'IA pour analyse
      const response = await fetch('https://misty-tooth-478d.sallitucludo.workers.dev', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          model: 'claude-sonnet-4-20250514',
          max_tokens: 4000,
          messages: [{
            role: 'user',
            content: `Analyse ce tableau de données de collecte/fundraising extrait d'un fichier Excel.

DONNÉES DU FICHIER:
${excelText}

IMPORTANT: Extrais TOUTES les données que tu trouves pour TOUTES les années présentes (2020, 2021, 2022, 2023, 2024, 2025, etc.).

Retourne un tableau JSON avec les données trouvées. Format STRICT (sans markdown, sans backticks, juste le JSON):

[
  {
    "nom": "nom du client/association",
    "secteur": "secteur en français (Social, Médical, Protection animale, Enfance, Aide internationale, Catholique, etc.) - déduis-le si non présent",
    "collecte2020": nombre ou null si pas trouvé,
    "dons2020": nombre ou null si pas trouvé,
    "collecte2021": nombre ou null si pas trouvé,
    "dons2021": nombre ou null si pas trouvé,
    "collecte2022": nombre ou null si pas trouvé,
    "dons2022": nombre ou null si pas trouvé,
    "collecte2023": nombre ou null si pas trouvé,
    "dons2023": nombre ou null si pas trouvé,
    "collecte2024": nombre ou null si pas trouvé,
    "dons2024": nombre ou null si pas trouvé,
    "collecte2025": nombre ou null si pas trouvé,
    "dons2025": nombre ou null si pas trouvé
  }
]

Règles:
- Extrais TOUS les clients/associations visibles
- Pour chaque client, extrais TOUTES les années présentes dans le tableau
- Convertis les montants en nombres entiers (1 534 669,00 € -> 1534669)
- Si une donnée n'est pas présente, mets null
- Ignore les lignes avec #DIV/0! ou erreurs ou totaux
- Retourne UNIQUEMENT le tableau JSON, rien d'autre`
          }]
        })
      });
      
      const apiData = await response.json();
      
      if (apiData.error) {
        throw new Error(apiData.error.message || 'Erreur API');
      }
      
      const text = apiData.content?.[0]?.text || '';
      console.log('Réponse API Excel:', text);
      
      // Parse le JSON
      const cleanJson = text.replace(/```json|```/g, '').trim();
      const parsed = JSON.parse(cleanJson);
      
      if (Array.isArray(parsed) && parsed.length > 0) {
        // Détecter les années qui ont des données
        const yearsWithData = new Set();
        parsed.forEach(item => {
          ['2020', '2021', '2022', '2023', '2024', '2025'].forEach(year => {
            if (item[`collecte${year}`] !== null && item[`collecte${year}`] !== undefined) {
              yearsWithData.add(year);
            }
          });
        });
        
        // Activer automatiquement les checkboxes pour les années trouvées
        const extraYears = [];
        yearsWithData.forEach(year => {
          if (year !== addStatsPeriode) {
            extraYears.push(year);
          }
        });
        setAddStatsExtraYears(extraYears);
        
        // Mapper les données
        const assosData = parsed.map((a, i) => ({
          id: i,
          nom: a.nom || `Client ${i+1}`,
          secteur: a.secteur || 'Social',
          clientId: '',
          isNewClient: false,
          collecte2020: a.collecte2020 ? String(a.collecte2020) : '',
          dons2020: a.dons2020 ? String(a.dons2020) : '',
          collecte2021: a.collecte2021 ? String(a.collecte2021) : '',
          dons2021: a.dons2021 ? String(a.dons2021) : '',
          collecte2022: a.collecte2022 ? String(a.collecte2022) : '',
          dons2022: a.dons2022 ? String(a.dons2022) : '',
          collecte2023: a.collecte2023 ? String(a.collecte2023) : '',
          dons2023: a.dons2023 ? String(a.dons2023) : '',
          collecte2024: a.collecte2024 ? String(a.collecte2024) : '',
          dons2024: a.dons2024 ? String(a.dons2024) : '',
          collecte2025: a.collecte2025 ? String(a.collecte2025) : '',
          dons2025: a.dons2025 ? String(a.dons2025) : ''
        }));
        
        // Essayer de matcher avec les clients existants
        assosData.forEach(asso => {
          const matchedClient = firebaseAssociations.find(fa => 
            fa.nom.toLowerCase().includes(asso.nom.toLowerCase()) || 
            asso.nom.toLowerCase().includes(fa.nom.toLowerCase())
          );
          if (matchedClient) {
            asso.clientId = matchedClient.id;
            asso.nom = matchedClient.nom;
            asso.secteur = matchedClient.secteur;
          }
        });
        
        setAddStatsMultiData(assosData);
        setAddStatsMode('excel');
        setAddStatsStep(4);
        
        const yearsFound = Array.from(yearsWithData).sort().join(', ');
        console.log(`✅ ${assosData.length} client(s) importé(s) depuis Excel - Années: ${yearsFound}`);
      } else {
        throw new Error('Aucune donnée valide trouvée dans le fichier Excel');
      }
      
    } catch (err) {
      console.error('Erreur import Excel:', err);
      setAddStatsError('Erreur: ' + err.message);
    }
    
    setAddStatsExcelLoading(false);
  };

  const handleImageUpload = (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    
    const reader = new FileReader();
    reader.onload = (event) => {
      const base64 = event.target.result.split(',')[1];
      setImportImage({ base64, type: file.type });
      setImportImagePreview(event.target.result);
    };
    reader.readAsDataURL(file);
  };

  const resetImport = () => {
    setImportImage(null);
    setImportImagePreview(null);
    setImportedData(null);
    setImportStep(1);
    setImportError('');
    setImportMode(null);
    setNbAssos(1);
    setMultiAssosData([]);
    setImportBenchmarkType('');
  };

  const initManualAssos = (count) => {
    const assos = [];
    for (let i = 0; i < count; i++) {
      assos.push({ id: i, nom: '', secteur: 'Social', collecte2024: '', collecte2025: '', dons2024: '', dons2025: '' });
    }
    setMultiAssosData(assos);
    setImportMode('manual');
    setImportStep(3);
  };

  const updateAssoData = (index, field, value) => {
    const updated = [...multiAssosData];
    updated[index] = { ...updated[index], [field]: value };
    setMultiAssosData(updated);
  };

  // Sauvegarder/enrichir une association dans Firebase
  const saveAssociationData = async (assoData, benchmarkType) => {
    const nomNormalized = assoData.nom.trim().toLowerCase();
    
    try {
      // Chercher si l'asso existe déjà (exactement ou similaire)
      const existingQuery = await getDocs(query(collection(db, 'associations_data'), where('nomNormalized', '==', nomNormalized)));
      
      const campaignData = {
        collecte2024: parseInt(assoData.collecte2024) || 0,
        collecte2025: parseInt(assoData.collecte2025) || 0,
        dons2024: parseInt(assoData.dons2024) || 0,
        dons2025: parseInt(assoData.dons2025) || 0,
        evolution: assoData.collecte2024 > 0 ? (((parseInt(assoData.collecte2025) || 0) - (parseInt(assoData.collecte2024) || 0)) / (parseInt(assoData.collecte2024) || 1) * 100).toFixed(1) : 0,
        lastUpdate: new Date().toISOString(),
        updatedBy: currentUser?.name || 'Anonyme'
      };

      if (!existingQuery.empty) {
        // Mise à jour de l'asso existante
        const docId = existingQuery.docs[0].id;
        const existingData = existingQuery.docs[0].data();
        
        await updateDoc(doc(db, 'associations_data', docId), {
          [`campagnes.${benchmarkType}`]: campaignData,
          secteur: assoData.secteur || existingData.secteur,
          lastUpdate: new Date().toISOString()
        });
        return { status: 'updated', name: existingData.nom };
      } else {
        // Nouvelle asso - retourner pour confirmation
        return { 
          status: 'new', 
          name: assoData.nom.trim(),
          data: assoData,
          campaignData,
          benchmarkType
        };
      }
    } catch (error) {
      console.error('Erreur sauvegarde association:', error);
      return { status: 'error' };
    }
  };

  // Fonction pour corriger les noms (retirer lettres en trop, typos communes)
  const correctAssoName = (name, existingNames) => {
    const cleanName = name.trim();
    const cleanNameLower = cleanName.toLowerCase();
    
    // Chercher une correspondance proche dans les noms existants
    for (const existing of existingNames) {
      const existingLower = existing.toLowerCase();
      
      // Match exact
      if (cleanNameLower === existingLower) return existing;
      
      // Différence d'une seule lettre (ajout ou suppression)
      if (Math.abs(cleanName.length - existing.length) === 1) {
        let differences = 0;
        const longer = cleanName.length > existing.length ? cleanNameLower : existingLower;
        const shorter = cleanName.length > existing.length ? existingLower : cleanNameLower;
        
        let j = 0;
        for (let i = 0; i < longer.length && differences <= 1; i++) {
          if (longer[i] !== shorter[j]) {
            differences++;
          } else {
            j++;
          }
        }
        if (differences <= 1) return existing;
      }
      
      // Différence d'une lettre (substitution)
      if (cleanName.length === existing.length) {
        let differences = 0;
        for (let i = 0; i < cleanName.length; i++) {
          if (cleanNameLower[i] !== existingLower[i]) differences++;
        }
        if (differences === 1) return existing;
      }
    }
    
    return cleanName; // Pas de correspondance trouvée
  };

  // Confirmer et sauvegarder une nouvelle association
  const confirmNewAssociation = async (confirmedName) => {
    const pending = pendingNewAssos[currentPendingIndex];
    if (!pending) return;
    
    try {
      await addDoc(collection(db, 'associations_data'), {
        nom: confirmedName,
        nomNormalized: confirmedName.toLowerCase(),
        secteur: pending.data.secteur || 'Social',
        campagnes: {
          [pending.benchmarkType]: pending.campaignData
        },
        createdAt: new Date().toISOString(),
        lastUpdate: new Date().toISOString(),
        createdBy: currentUser?.name || 'Anonyme'
      });
    } catch (error) {
      console.error('Erreur création association:', error);
    }
    
    // Passer à la suivante ou fermer
    if (currentPendingIndex < pendingNewAssos.length - 1) {
      setCurrentPendingIndex(currentPendingIndex + 1);
      setEditingNewAssoName(pendingNewAssos[currentPendingIndex + 1].name);
    } else {
      setShowNewAssoConfirm(false);
      setPendingNewAssos([]);
      setCurrentPendingIndex(0);
      alert('✅ Toutes les associations ont été enregistrées !');
    }
  };

  // Sauvegarder toutes les associations d'un benchmark (avec vérification)
  const saveAllBenchmarkAssociations = async (assosData, benchmarkType) => {
    const existingNames = firebaseAssociations.map(a => a.nom);
    const newAssosToConfirm = [];
    
    for (const asso of assosData) {
      if (asso.nom && asso.nom.trim()) {
        // Corriger le nom si possible
        const correctedName = correctAssoName(asso.nom, existingNames);
        const assoWithCorrectedName = { ...asso, nom: correctedName };
        
        const result = await saveAssociationData(assoWithCorrectedName, benchmarkType);
        
        if (result.status === 'new') {
          newAssosToConfirm.push({
            originalName: asso.nom,
            name: correctedName,
            data: asso,
            campaignData: result.campaignData,
            benchmarkType
          });
        }
      }
    }
    
    // Si nouvelles associations, demander confirmation
    if (newAssosToConfirm.length > 0) {
      setPendingNewAssos(newAssosToConfirm);
      setCurrentPendingIndex(0);
      setEditingNewAssoName(newAssosToConfirm[0].name);
      setShowNewAssoConfirm(true);
    }
  };

  // Sauvegarder un benchmark dans Firebase
  const saveBenchmark = async (benchmarkData) => {
    const newBenchmark = {
      date: new Date().toISOString(),
      user: currentUser?.name || 'Anonyme',
      type: benchmarkData.type || '',
      nbAssos: benchmarkData.nbAssos,
      moyCollecte: benchmarkData.moyCollecte,
      moyDons: benchmarkData.moyDons,
      moyDm: benchmarkData.moyDm,
      secteurs: benchmarkData.secteurs || [],
      assos: benchmarkData.assos || []
    };
    try {
      const docRef = await addDoc(collection(db, 'benchmarks'), newBenchmark);
      
      // Sauvegarder aussi les associations enrichies
      if (benchmarkData.fullAssosData && benchmarkData.type) {
        await saveAllBenchmarkAssociations(benchmarkData.fullAssosData, benchmarkData.type);
      }
      
      return docRef.id;
    } catch (error) {
      console.error('Erreur sauvegarde Firebase:', error);
      alert('Erreur lors de la sauvegarde');
      return null;
    }
  };

  const deleteBenchmark = async (id) => {
    try {
      await deleteDoc(doc(db, 'benchmarks', id));
    } catch (error) {
      console.error('Erreur suppression Firebase:', error);
      alert('Erreur lors de la suppression');
    }
  };

  const handleLogin = () => {
    if (email === 'admin@collecte.fr' && password === 'admin') { setCurrentUser({ id: 1, role: 'admin', name: 'Ludo Admin' }); setActiveTab('graphiques'); setLoginError(''); }
    else if (email === 'user' && password === 'user') { setCurrentUser({ id: 2, role: 'user', name: 'Utilisateur' }); setActiveTab('graphiques'); setLoginError(''); }
    else { setLoginError('Identifiants incorrects'); }
  };
  const handleLogout = () => { setCurrentUser(null); setEmail(''); setPassword(''); };
  const openNewForm = () => { setEditingAssoc(null); setFormNom(''); setFormCategorie(CATEGORIES[0]); setFormTypeCollecte(''); setFormCollecte2024(''); setFormDons2024(''); setFormCollecte2025(''); setFormDons2025(''); setShowForm(true); };
  const openEditForm = (assoc) => { setEditingAssoc(assoc); setFormNom(assoc.nom); setFormCategorie(assoc.categorie); setFormTypeCollecte(assoc.typeCollecte || 'fin_annee'); setFormCollecte2024(assoc.collecte2024); setFormDons2024(assoc.dons2024); setFormCollecte2025(assoc.collecte2025); setFormDons2025(assoc.dons2025); setShowForm(true); };
  const handleSave = () => {
    if (!formNom || !formCollecte2024 || !formDons2024) return;
    const newAssoc = { id: editingAssoc ? editingAssoc.id : Date.now(), userId: editingAssoc ? editingAssoc.userId : currentUser.id, nom: formNom, categorie: formCategorie, typeCollecte: formTypeCollecte, collecte2024: parseInt(formCollecte2024) || 0, dons2024: parseInt(formDons2024) || 0, collecte2025: parseInt(formCollecte2025) || 0, dons2025: parseInt(formDons2025) || 0 };
    if (editingAssoc) { setAssociations(associations.map(a => a.id === editingAssoc.id ? newAssoc : a)); } else { setAssociations([...associations, newAssoc]); }
    setShowForm(false); setEditingAssoc(null);
  };
  const confirmDelete = (id) => { setAssociations(associations.filter(a => a.id !== id)); setDeleteId(null); };

  // Fonction pour copier un bloc en image dans le presse-papier
  const copyBlockAsImage = async (elementId) => {
    const element = document.getElementById(elementId);
    if (!element) return;
    try {
      const canvas = await html2canvas(element, { 
        backgroundColor: '#1a1a2e',
        scale: 2,
        logging: false
      });
      canvas.toBlob(async (blob) => {
        try {
          await navigator.clipboard.write([
            new ClipboardItem({ 'image/png': blob })
          ]);
          alert('✅ Image copiée dans le presse-papier !');
        } catch (err) {
          // Fallback: télécharger si copie échoue
          const link = document.createElement('a');
          link.download = `${elementId}.png`;
          link.href = canvas.toDataURL();
          link.click();
          alert('📥 Image téléchargée (copie non supportée sur ce navigateur)');
        }
      });
    } catch (err) {
      console.error('Erreur capture:', err);
      alert('Erreur lors de la capture');
    }
  };

  // Fonction pour télécharger un bloc en image PNG
  const downloadBlockAsImage = async (elementId, filename) => {
    const element = document.getElementById(elementId);
    if (!element) return;
    try {
      const canvas = await html2canvas(element, { 
        backgroundColor: '#1a1a2e',
        scale: 2,
        logging: false
      });
      const link = document.createElement('a');
      link.download = `${filename || elementId}.png`;
      link.href = canvas.toDataURL('image/png');
      link.click();
    } catch (err) {
      console.error('Erreur capture:', err);
      alert('Erreur lors de la capture');
    }
  };

  // LOGIN PAGE
  if (!currentUser) {
    return (
      <div style={{ 
        minHeight: '100vh', 
        background: 'linear-gradient(135deg, #0a0a1a 0%, #1a1a3e 50%, #0a1628 100%)', 
        display: 'flex', 
        alignItems: 'center', 
        justifyContent: 'center', 
        padding: '16px',
        position: 'relative',
        overflow: 'hidden'
      }}>
        {/* Animated background elements */}
        <div style={{ position: 'absolute', inset: 0, overflow: 'hidden', pointerEvents: 'none' }}>
          {/* Floating orbs */}
          <div style={{
            position: 'absolute',
            top: '10%',
            left: '10%',
            width: '400px',
            height: '400px',
            background: 'radial-gradient(circle, rgba(0,217,255,0.15) 0%, transparent 70%)',
            borderRadius: '50%',
            filter: 'blur(60px)',
            animation: 'float1 8s ease-in-out infinite'
          }}></div>
          <div style={{
            position: 'absolute',
            bottom: '10%',
            right: '10%',
            width: '350px',
            height: '350px',
            background: 'radial-gradient(circle, rgba(255,152,0,0.12) 0%, transparent 70%)',
            borderRadius: '50%',
            filter: 'blur(60px)',
            animation: 'float2 10s ease-in-out infinite'
          }}></div>
          <div style={{
            position: 'absolute',
            top: '50%',
            right: '20%',
            width: '300px',
            height: '300px',
            background: 'radial-gradient(circle, rgba(156,39,176,0.1) 0%, transparent 70%)',
            borderRadius: '50%',
            filter: 'blur(50px)',
            animation: 'float3 12s ease-in-out infinite'
          }}></div>
          
          {/* Grid pattern */}
          <div style={{
            position: 'absolute',
            inset: 0,
            backgroundImage: 'linear-gradient(rgba(255,255,255,0.02) 1px, transparent 1px), linear-gradient(90deg, rgba(255,255,255,0.02) 1px, transparent 1px)',
            backgroundSize: '60px 60px',
            opacity: 0.5
          }}></div>
          
          {/* Animated particles */}
          {[...Array(20)].map((_, i) => (
            <div key={i} style={{
              position: 'absolute',
              width: `${Math.random() * 4 + 2}px`,
              height: `${Math.random() * 4 + 2}px`,
              background: i % 3 === 0 ? '#00d9ff' : i % 3 === 1 ? '#ff9800' : '#9c27b0',
              borderRadius: '50%',
              left: `${Math.random() * 100}%`,
              top: `${Math.random() * 100}%`,
              opacity: Math.random() * 0.5 + 0.2,
              animation: `particle ${Math.random() * 10 + 10}s linear infinite`,
              animationDelay: `${Math.random() * 5}s`
            }}></div>
          ))}
        </div>
        
        {/* CSS Animations */}
        <style>{`
          @keyframes float1 {
            0%, 100% { transform: translate(0, 0) scale(1); }
            33% { transform: translate(30px, -30px) scale(1.1); }
            66% { transform: translate(-20px, 20px) scale(0.9); }
          }
          @keyframes float2 {
            0%, 100% { transform: translate(0, 0) scale(1); }
            33% { transform: translate(-40px, 20px) scale(1.15); }
            66% { transform: translate(30px, -40px) scale(0.85); }
          }
          @keyframes float3 {
            0%, 100% { transform: translate(0, 0) rotate(0deg); }
            50% { transform: translate(-30px, 30px) rotate(180deg); }
          }
          @keyframes particle {
            0% { transform: translateY(0) translateX(0); opacity: 0; }
            10% { opacity: 0.6; }
            90% { opacity: 0.6; }
            100% { transform: translateY(-100vh) translateX(20px); opacity: 0; }
          }
          @keyframes pulse {
            0%, 100% { box-shadow: 0 0 0 0 rgba(0,217,255,0.4); }
            50% { box-shadow: 0 0 0 15px rgba(0,217,255,0); }
          }
          @keyframes shimmer {
            0% { background-position: -200% center; }
            100% { background-position: 200% center; }
          }
          @keyframes glow {
            0%, 100% { filter: drop-shadow(0 0 20px rgba(0,217,255,0.5)); }
            50% { filter: drop-shadow(0 0 40px rgba(0,217,255,0.8)); }
          }
        `}</style>
        
        {/* Login Card */}
        <div style={{ 
          background: 'rgba(20,20,40,0.8)', 
          backdropFilter: 'blur(20px)',
          borderRadius: '28px', 
          padding: '48px 40px', 
          width: '100%', 
          maxWidth: '440px', 
          border: '1px solid rgba(255,255,255,0.1)',
          boxShadow: '0 25px 80px -20px rgba(0,0,0,0.5), 0 0 50px rgba(0,217,255,0.1)',
          position: 'relative',
          zIndex: 10
        }}>
          {/* Glowing border effect */}
          <div style={{
            position: 'absolute',
            inset: '-2px',
            borderRadius: '30px',
            background: 'linear-gradient(135deg, rgba(0,217,255,0.3), rgba(255,152,0,0.2), rgba(156,39,176,0.3))',
            zIndex: -1,
            opacity: 0.5,
            filter: 'blur(1px)'
          }}></div>
          
          <div style={{ textAlign: 'center', marginBottom: '40px' }}>
            {/* Animated Logo */}
            <div style={{ 
              width: '80px', 
              height: '80px', 
              background: 'linear-gradient(135deg, #00d9ff 0%, #0066ff 50%, #00d9ff 100%)', 
              backgroundSize: '200% 200%',
              borderRadius: '20px', 
              margin: '0 auto 24px', 
              display: 'flex', 
              alignItems: 'center', 
              justifyContent: 'center', 
              fontSize: '36px',
              boxShadow: '0 10px 40px rgba(0,217,255,0.4)',
              animation: 'glow 3s ease-in-out infinite'
            }}>
              📊
            </div>
            
            <h1 style={{ 
              color: '#fff', 
              fontSize: '32px', 
              fontWeight: '700', 
              margin: '0 0 8px',
              letterSpacing: '-0.5px'
            }}>
              Compar<span style={{ 
                background: 'linear-gradient(135deg, #00d9ff, #0099ff)',
                WebkitBackgroundClip: 'text',
                WebkitTextFillColor: 'transparent'
              }}>Asso</span>
            </h1>
            <p style={{ 
              color: 'rgba(255,255,255,0.5)', 
              fontSize: '15px', 
              margin: 0,
              fontWeight: '400'
            }}>
              Plateforme de suivi des collectes
            </p>
          </div>
          
          <div style={{ marginBottom: '20px' }}>
            <label style={{ 
              display: 'block', 
              color: 'rgba(255,255,255,0.6)', 
              fontSize: '12px', 
              marginBottom: '8px',
              fontWeight: '600',
              letterSpacing: '0.5px'
            }}>EMAIL</label>
            <input 
              type="text" 
              value={email} 
              onChange={(e) => setEmail(e.target.value)} 
              onKeyDown={(e) => e.key === 'Enter' && handleLogin()} 
              placeholder="votre@email.com"
              style={{ 
                width: '100%', 
                padding: '16px 18px', 
                background: 'rgba(255,255,255,0.05)', 
                border: '2px solid rgba(255,255,255,0.1)', 
                borderRadius: '14px', 
                color: '#fff', 
                fontSize: '16px',
                transition: 'all 0.3s ease',
                outline: 'none'
              }} 
              onFocus={(e) => {
                e.target.style.borderColor = 'rgba(0,217,255,0.5)';
                e.target.style.boxShadow = '0 0 20px rgba(0,217,255,0.15)';
              }}
              onBlur={(e) => {
                e.target.style.borderColor = 'rgba(255,255,255,0.1)';
                e.target.style.boxShadow = 'none';
              }}
            />
          </div>
          
          <div style={{ marginBottom: '28px' }}>
            <label style={{ 
              display: 'block', 
              color: 'rgba(255,255,255,0.6)', 
              fontSize: '12px', 
              marginBottom: '8px',
              fontWeight: '600',
              letterSpacing: '0.5px'
            }}>MOT DE PASSE</label>
            <input 
              type="password" 
              value={password} 
              onChange={(e) => setPassword(e.target.value)} 
              onKeyDown={(e) => e.key === 'Enter' && handleLogin()} 
              placeholder="••••••••"
              style={{ 
                width: '100%', 
                padding: '16px 18px', 
                background: 'rgba(255,255,255,0.05)', 
                border: '2px solid rgba(255,255,255,0.1)', 
                borderRadius: '14px', 
                color: '#fff', 
                fontSize: '16px',
                transition: 'all 0.3s ease',
                outline: 'none'
              }}
              onFocus={(e) => {
                e.target.style.borderColor = 'rgba(0,217,255,0.5)';
                e.target.style.boxShadow = '0 0 20px rgba(0,217,255,0.15)';
              }}
              onBlur={(e) => {
                e.target.style.borderColor = 'rgba(255,255,255,0.1)';
                e.target.style.boxShadow = 'none';
              }}
            />
          </div>
          
          {loginError && (
            <div style={{ 
              background: 'rgba(255,82,82,0.1)', 
              border: '1px solid rgba(255,82,82,0.3)', 
              borderRadius: '12px', 
              padding: '12px 16px', 
              marginBottom: '20px', 
              color: '#ff5252', 
              fontSize: '14px',
              display: 'flex',
              alignItems: 'center',
              gap: '10px'
            }}>
              <span>⚠️</span> {loginError}
            </div>
          )}
          
          <button 
            onClick={handleLogin} 
            style={{ 
              width: '100%', 
              padding: '18px', 
              background: 'linear-gradient(135deg, #00d9ff 0%, #0077ff 100%)', 
              border: 'none', 
              borderRadius: '14px', 
              color: '#fff', 
              fontSize: '16px', 
              fontWeight: '700', 
              cursor: 'pointer',
              boxShadow: '0 10px 30px rgba(0,153,255,0.4)',
              transition: 'all 0.3s ease',
              position: 'relative',
              overflow: 'hidden'
            }}
            onMouseOver={(e) => {
              e.currentTarget.style.transform = 'translateY(-2px)';
              e.currentTarget.style.boxShadow = '0 15px 40px rgba(0,153,255,0.5)';
            }}
            onMouseOut={(e) => {
              e.currentTarget.style.transform = 'translateY(0)';
              e.currentTarget.style.boxShadow = '0 10px 30px rgba(0,153,255,0.4)';
            }}
          >
            Se connecter
          </button>
          
          {/* Stats preview */}
          <div style={{ 
            marginTop: '32px', 
            paddingTop: '24px', 
            borderTop: '1px solid rgba(255,255,255,0.08)',
            display: 'flex',
            justifyContent: 'center',
            gap: '32px'
          }}>
            <div style={{ textAlign: 'center' }}>
              <p style={{ color: '#00d9ff', fontSize: '24px', fontWeight: '700', margin: '0 0 4px' }}>19+</p>
              <p style={{ color: 'rgba(255,255,255,0.4)', fontSize: '11px', margin: 0, textTransform: 'uppercase', letterSpacing: '0.5px' }}>Associations</p>
            </div>
            <div style={{ textAlign: 'center' }}>
              <p style={{ color: '#ff9800', fontSize: '24px', fontWeight: '700', margin: '0 0 4px' }}>3</p>
              <p style={{ color: 'rgba(255,255,255,0.4)', fontSize: '11px', margin: 0, textTransform: 'uppercase', letterSpacing: '0.5px' }}>Campagnes</p>
            </div>
            <div style={{ textAlign: 'center' }}>
              <p style={{ color: '#9c27b0', fontSize: '24px', fontWeight: '700', margin: '0 0 4px' }}>100%</p>
              <p style={{ color: 'rgba(255,255,255,0.4)', fontSize: '11px', margin: 0, textTransform: 'uppercase', letterSpacing: '0.5px' }}>Anonyme</p>
            </div>
          </div>
        </div>
      </div>
    );
  }

  const isAdmin = currentUser.role === 'admin';
  const myAssociations = associations;
  const filteredAssociations = myAssociations.filter(a => filterCategorie === 'all' || a.categorie === filterCategorie);
  const totalCollecte2024 = filteredAssociations.reduce((sum, a) => sum + a.collecte2024, 0);
  const totalCollecte2025 = filteredAssociations.reduce((sum, a) => sum + a.collecte2025, 0);
  const totalDons2024 = filteredAssociations.reduce((sum, a) => sum + a.dons2024, 0);
  const totalDons2025 = filteredAssociations.reduce((sum, a) => sum + a.dons2025, 0);
  const grosClients = associations.filter(a => a.collecte2024 >= 3000000 || a.collecte2025 >= 3000000);
  const inputStyle = { width: '100%', padding: '12px 14px', background: 'rgba(255,255,255,0.05)', border: '1px solid rgba(255,255,255,0.1)', borderRadius: '8px', color: '#fff', fontSize: '14px', boxSizing: 'border-box' };

  return (
    <div style={{ minHeight: '100vh', background: '#0d1117', color: '#fff' }}>
      {deleteId && (
        <div style={{ position: 'fixed', top: 0, left: 0, right: 0, bottom: 0, background: 'rgba(0,0,0,0.8)', display: 'flex', alignItems: 'center', justifyContent: 'center', zIndex: 1000 }}>
          <div style={{ background: '#1a1a2e', borderRadius: '16px', padding: '32px', maxWidth: '400px', textAlign: 'center' }}>
            <p style={{ fontSize: '18px', marginBottom: '24px' }}>Supprimer cette association ?</p>
            <div style={{ display: 'flex', gap: '12px', justifyContent: 'center' }}>
              <button onClick={() => setDeleteId(null)} style={{ padding: '12px 24px', background: 'rgba(255,255,255,0.1)', border: 'none', borderRadius: '8px', color: '#fff', cursor: 'pointer' }}>Annuler</button>
              <button onClick={() => confirmDelete(deleteId)} style={{ padding: '12px 24px', background: '#ff5252', border: 'none', borderRadius: '8px', color: '#fff', cursor: 'pointer' }}>Supprimer</button>
            </div>
          </div>
        </div>
      )}

      {showAccessDenied && (
        <div style={{ position: 'fixed', top: 0, left: 0, right: 0, bottom: 0, background: 'rgba(0,0,0,0.8)', display: 'flex', alignItems: 'center', justifyContent: 'center', zIndex: 1000 }} onClick={() => setShowAccessDenied(false)}>
          <div style={{ background: '#1a1a2e', borderRadius: '16px', padding: '32px', maxWidth: '380px', textAlign: 'center', border: '1px solid rgba(255,82,82,0.3)' }} onClick={(e) => e.stopPropagation()}>
            <div style={{ fontSize: '64px', marginBottom: '16px' }}>🚫</div>
            <h2 style={{ color: '#ff5252', fontSize: '20px', marginBottom: '12px' }}>🚫 Accès refusé !</h2>
            <p style={{ color: 'rgba(255,255,255,0.7)', fontSize: '14px', marginBottom: '24px' }}>
              Seul l'admin peut ajouter une association
            </p>
            <button onClick={() => setShowAccessDenied(false)} style={{ padding: '12px 28px', background: 'rgba(255,255,255,0.1)', border: '1px solid rgba(255,255,255,0.2)', borderRadius: '8px', color: '#fff', fontSize: '14px', cursor: 'pointer' }}>
              J'ai compris, je reste à ma place 😅
            </button>
          </div>
        </div>
      )}

      {/* POPUP CONFIRMATION NOUVELLE ASSOCIATION */}
      {showNewAssoConfirm && pendingNewAssos.length > 0 && (
        <div style={{ position: 'fixed', top: 0, left: 0, right: 0, bottom: 0, background: 'rgba(0,0,0,0.85)', display: 'flex', alignItems: 'center', justifyContent: 'center', zIndex: 1100 }}>
          <div style={{ background: 'linear-gradient(135deg, #1a1a2e 0%, #16213e 100%)', borderRadius: '20px', padding: '32px', maxWidth: '500px', width: '90%', border: '1px solid rgba(255,193,7,0.3)', boxShadow: '0 20px 60px rgba(0,0,0,0.5)' }} onClick={(e) => e.stopPropagation()}>
            <div style={{ textAlign: 'center', marginBottom: '24px' }}>
              <div style={{ fontSize: '56px', marginBottom: '12px' }}>🆕</div>
              <h2 style={{ color: '#ffc107', fontSize: '20px', margin: '0 0 8px' }}>Nouvelle association détectée</h2>
              <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '13px', margin: 0 }}>
                {currentPendingIndex + 1} / {pendingNewAssos.length} nouvelle{pendingNewAssos.length > 1 ? 's' : ''} association{pendingNewAssos.length > 1 ? 's' : ''}
              </p>
            </div>
            
            <div style={{ background: 'rgba(255,193,7,0.1)', borderRadius: '12px', padding: '20px', marginBottom: '24px', border: '1px solid rgba(255,193,7,0.2)' }}>
              <p style={{ color: 'rgba(255,255,255,0.6)', fontSize: '12px', margin: '0 0 8px' }}>Cette association n'existe pas encore dans la base de données :</p>
              <p style={{ color: '#fff', fontSize: '16px', fontWeight: '600', margin: '0 0 16px', padding: '12px', background: 'rgba(0,0,0,0.3)', borderRadius: '8px' }}>
                "{pendingNewAssos[currentPendingIndex]?.originalName}"
              </p>
              <p style={{ color: 'rgba(255,255,255,0.6)', fontSize: '12px', margin: '0 0 8px' }}>Confirmez ou corrigez le nom :</p>
              <input 
                type="text" 
                value={editingNewAssoName} 
                onChange={(e) => setEditingNewAssoName(e.target.value)}
                style={{ 
                  width: '100%', 
                  padding: '14px 16px', 
                  background: 'rgba(255,255,255,0.1)', 
                  border: '2px solid rgba(255,193,7,0.4)', 
                  borderRadius: '10px', 
                  color: '#fff', 
                  fontSize: '16px',
                  fontWeight: '600'
                }} 
              />
            </div>
            
            <div style={{ display: 'flex', gap: '12px' }}>
              <button 
                onClick={() => {
                  // Ignorer cette association
                  if (currentPendingIndex < pendingNewAssos.length - 1) {
                    setCurrentPendingIndex(currentPendingIndex + 1);
                    setEditingNewAssoName(pendingNewAssos[currentPendingIndex + 1].name);
                  } else {
                    setShowNewAssoConfirm(false);
                    setPendingNewAssos([]);
                    setCurrentPendingIndex(0);
                  }
                }}
                style={{ 
                  flex: 1, 
                  padding: '14px', 
                  background: 'rgba(255,255,255,0.05)', 
                  border: '1px solid rgba(255,255,255,0.15)', 
                  borderRadius: '10px', 
                  color: 'rgba(255,255,255,0.7)', 
                  fontSize: '14px', 
                  cursor: 'pointer' 
                }}
              >
                ⏭️ Ignorer
              </button>
              <button 
                onClick={() => confirmNewAssociation(editingNewAssoName)}
                style={{ 
                  flex: 2, 
                  padding: '14px', 
                  background: 'linear-gradient(135deg, #ffc107 0%, #ff9800 100%)', 
                  border: 'none', 
                  borderRadius: '10px', 
                  color: '#000', 
                  fontSize: '14px', 
                  fontWeight: '600', 
                  cursor: 'pointer' 
                }}
              >
                ✅ Confirmer et enregistrer
              </button>
            </div>
            
            {pendingNewAssos.length > 1 && (
              <p style={{ color: 'rgba(255,255,255,0.4)', fontSize: '11px', textAlign: 'center', marginTop: '16px', margin: '16px 0 0' }}>
                💡 Vous pouvez aussi ignorer pour ne pas ajouter cette association
              </p>
            )}
          </div>
        </div>
      )}

      {presentationMode && (
        <div style={{ position: 'fixed', top: 0, left: 0, right: 0, bottom: 0, background: presentationLight ? '#f5f5f5' : 'linear-gradient(135deg, #0d1117 0%, #1a1f2e 100%)', zIndex: 2000, overflow: 'auto', transition: 'background 0.3s' }}>
          <div style={{ position: 'fixed', top: '20px', right: '20px', display: 'flex', gap: '12px', zIndex: 2001 }}>
            <select value={presentationClient} onChange={(e) => setPresentationClient(e.target.value)} style={{ padding: '12px 16px', background: presentationLight ? '#333' : 'rgba(255,255,255,0.1)', border: 'none', borderRadius: '25px', color: '#fff', fontSize: '14px', cursor: 'pointer', minWidth: '200px' }}>
              <option value="">-- Sélectionner un client --</option>
              {dashboardAssociations.filter(a => {
                if (a.typeCollecte !== graphFilterType) return false;
                if (graphFilterMontant === 'moins_1m' && a.collecte2024 >= 1000000) return false;
                if (graphFilterMontant === 'plus_1m' && a.collecte2024 < 1000000) return false;
                if (filterCategorie !== 'all' && a.categorie !== filterCategorie) return false;
                return true;
              }).map(a => <option key={a.id} value={a.id}>{a.nom}</option>)}
            </select>
            <button onClick={() => setPresentationLight(!presentationLight)} style={{ background: presentationLight ? '#333' : 'rgba(255,255,255,0.1)', border: 'none', borderRadius: '25px', padding: '12px 20px', color: presentationLight ? '#fff' : '#fff', fontSize: '14px', cursor: 'pointer', display: 'flex', alignItems: 'center', gap: '8px' }}>{presentationLight ? '🌙 Sombre' : '☀️ Clair'}</button>
            <button onClick={() => { setPresentationMode(false); setPresentationLight(false); setPresentationClient(''); }} style={{ background: presentationLight ? '#333' : 'rgba(255,255,255,0.1)', border: 'none', borderRadius: '50%', width: '50px', height: '50px', color: '#fff', fontSize: '24px', cursor: 'pointer' }}>✕</button>
          </div>
          
          <div style={{ padding: '60px 80px', maxWidth: '1400px', margin: '0 auto' }}>
            <div style={{ textAlign: 'center', marginBottom: '60px' }}>
              <h1 style={{ fontSize: '48px', fontWeight: '700', color: '#00d9ff', margin: '0 0 16px' }}>📊 ComparAsso</h1>
              <p style={{ fontSize: '24px', color: presentationLight ? 'rgba(0,0,0,0.5)' : 'rgba(255,255,255,0.6)' }}>
                Bilan des collectes {graphFilterType === 'fin_annee' ? 'Fin d\'année' : graphFilterType === 'ifi' ? 'IFI' : 'Annuelles'} 25 vs 24
                {graphFilterMontant !== 'all' && ` • ${graphFilterMontant === 'moins_1m' ? '< 1M€' : '≥ 1M€'}`}
                {filterCategorie !== 'all' && ` • ${filterCategorie}`}
              </p>
            </div>
            
            {(() => {
              // Utiliser les mêmes filtres que le dashboard
              const presAssociations = dashboardAssociations.filter(a => {
                if (a.typeCollecte !== graphFilterType) return false;
                if (graphFilterMontant === 'moins_1m' && a.collecte2024 >= 1000000) return false;
                if (graphFilterMontant === 'plus_1m' && a.collecte2024 < 1000000) return false;
                if (filterCategorie !== 'all' && a.categorie !== filterCategorie) return false;
                return true;
              });
              
              const presTotal2024 = presAssociations.reduce((s, a) => s + a.collecte2024, 0);
              const presTotal2025 = presAssociations.reduce((s, a) => s + a.collecte2025, 0);
              const presDons2024 = presAssociations.reduce((s, a) => s + a.dons2024, 0);
              const presDons2025 = presAssociations.reduce((s, a) => s + a.dons2025, 0);
              const presEvolCollecte = presTotal2024 > 0 ? ((presTotal2025 - presTotal2024) / presTotal2024 * 100).toFixed(1) : 0;
              const presEvolDons = presDons2024 > 0 ? ((presDons2025 - presDons2024) / presDons2024 * 100).toFixed(1) : 0;
              
              const dm2024Total = presDons2024 > 0 ? presTotal2024 / presDons2024 : 0;
              const dm2025Total = presDons2025 > 0 ? presTotal2025 / presDons2025 : 0;
              const evolDmMarche = dm2024Total > 0 ? ((dm2025Total - dm2024Total) / dm2024Total * 100).toFixed(1) : 0;
              
              const statsByCategorie = CATEGORIES.map(cat => {
                const catAssos = presAssociations.filter(a => a.categorie === cat);
                const total2024 = catAssos.reduce((s, a) => s + a.collecte2024, 0);
                const total2025 = catAssos.reduce((s, a) => s + a.collecte2025, 0);
                return { categorie: cat, total2024, total2025, evol: total2024 > 0 ? ((total2025 - total2024) / total2024 * 100) : 0, count: catAssos.length };
              }).filter(s => s.count > 0).sort((a, b) => b.evol - a.evol);
              
              const selectedClient = presentationClient ? presAssociations.find(a => a.id === presentationClient) : null;
              const clientEvolCollecte = selectedClient && selectedClient.collecte2024 > 0 ? ((selectedClient.collecte2025 - selectedClient.collecte2024) / selectedClient.collecte2024 * 100).toFixed(1) : 0;
              const clientEvolDons = selectedClient && selectedClient.dons2024 > 0 ? ((selectedClient.dons2025 - selectedClient.dons2024) / selectedClient.dons2024 * 100).toFixed(1) : 0;
              const clientDm2024 = selectedClient && selectedClient.dons2024 > 0 ? Math.round(selectedClient.collecte2024 / selectedClient.dons2024) : 0;
              const clientDm2025 = selectedClient && selectedClient.dons2025 > 0 ? Math.round(selectedClient.collecte2025 / selectedClient.dons2025) : 0;
              const clientEvolDm = clientDm2024 > 0 ? ((clientDm2025 - clientDm2024) / clientDm2024 * 100).toFixed(1) : 0;
              
              // Top 5 progressions
              const top5 = [...presAssociations]
                .filter(a => a.collecte2024 > 0)
                .map(a => ({ ...a, evol: ((a.collecte2025 - a.collecte2024) / a.collecte2024 * 100) }))
                .sort((a, b) => b.evol - a.evol)
                .slice(0, 5);
              
              return (
                <>
                  {/* INFOS CLIENT SÉLECTIONNÉ */}
                  {selectedClient && (
                    <div style={{ background: 'linear-gradient(135deg, rgba(0,217,255,0.15) 0%, rgba(0,153,255,0.1) 100%)', borderRadius: '20px', padding: '32px 40px', border: '2px solid rgba(0,217,255,0.3)', marginBottom: '40px' }}>
                      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '24px' }}>
                        <div>
                          <h2 style={{ fontSize: '32px', fontWeight: '700', color: '#00d9ff', margin: '0 0 8px' }}>{selectedClient.nom}</h2>
                          <p style={{ fontSize: '16px', color: presentationLight ? 'rgba(0,0,0,0.5)' : 'rgba(255,255,255,0.5)', margin: 0 }}>{selectedClient.categorie} • {graphFilterType === 'fin_annee' ? 'Campagne FA' : graphFilterType === 'ifi' ? 'Campagne IFI' : 'Collecte annuelle'} 25 vs 24</p>
                        </div>
                      </div>
                      <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(140px, 1fr))', gap: '24px' }}>
                        <div style={{ background: presentationLight ? '#0d1117' : 'rgba(0,0,0,0.3)', borderRadius: '16px', padding: '24px', textAlign: 'center' }}>
                          <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '14px', margin: '0 0 12px' }}>Évolution collecte</p>
                          <p style={{ color: clientEvolCollecte >= 0 ? '#4caf50' : '#ff5252', fontSize: '36px', fontWeight: '700', margin: '0 0 8px' }}>{clientEvolCollecte >= 0 ? '+' : ''}{clientEvolCollecte}%</p>
                          <p style={{ color: 'rgba(255,255,255,0.4)', fontSize: '13px', margin: 0 }}>{formatMontant(selectedClient.collecte2024)} → {formatMontant(selectedClient.collecte2025)}</p>
                        </div>
                        <div style={{ background: presentationLight ? '#0d1117' : 'rgba(0,0,0,0.3)', borderRadius: '16px', padding: '24px', textAlign: 'center' }}>
                          <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '14px', margin: '0 0 12px' }}>Évolution dons</p>
                          <p style={{ color: clientEvolDons >= 0 ? '#4caf50' : '#ff5252', fontSize: '36px', fontWeight: '700', margin: '0 0 8px' }}>{clientEvolDons >= 0 ? '+' : ''}{clientEvolDons}%</p>
                          <p style={{ color: 'rgba(255,255,255,0.4)', fontSize: '13px', margin: 0 }}>{formatNumber(selectedClient.dons2024)} → {formatNumber(selectedClient.dons2025)}</p>
                        </div>
                        <div style={{ background: presentationLight ? '#0d1117' : 'rgba(0,0,0,0.3)', borderRadius: '16px', padding: '24px', textAlign: 'center' }}>
                          <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '14px', margin: '0 0 12px' }}>Évolution don moyen</p>
                          <p style={{ color: clientEvolDm >= 0 ? '#4caf50' : '#ff5252', fontSize: '36px', fontWeight: '700', margin: '0 0 8px' }}>{clientEvolDm >= 0 ? '+' : ''}{clientEvolDm}%</p>
                          <p style={{ color: 'rgba(255,255,255,0.4)', fontSize: '13px', margin: 0 }}>{clientDm2024} € → {clientDm2025} €</p>
                        </div>
                      </div>
                    </div>
                  )}
                  
                  {/* VISION GLOBALE */}
                  <div style={{ background: presentationLight ? '#1a1f2e' : 'rgba(255,255,255,0.03)', borderRadius: '20px', padding: '40px', border: presentationLight ? 'none' : '1px solid rgba(255,255,255,0.06)', marginBottom: '40px' }}>
                    <h2 style={{ fontSize: '22px', marginBottom: '32px', color: '#4caf50' }}>🌍 Vision globale ({presAssociations.length} associations)</h2>
                    <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(140px, 1fr))', gap: '32px' }}>
                      <div style={{ background: presentationLight ? '#0d1117' : 'rgba(0,0,0,0.2)', borderRadius: '16px', padding: '32px', textAlign: 'center' }}>
                        <p style={{ color: presentationLight ? 'rgba(255,255,255,0.6)' : 'rgba(255,255,255,0.5)', fontSize: '16px', margin: '0 0 16px' }}>Évolution collecte</p>
                        <p style={{ color: presEvolCollecte >= 0 ? '#4caf50' : '#ff5252', fontSize: '52px', fontWeight: '700', margin: '0 0 8px' }}>{presEvolCollecte >= 0 ? '+' : ''}{presEvolCollecte}%</p>
                        <p style={{ color: presentationLight ? 'rgba(255,255,255,0.5)' : 'rgba(255,255,255,0.4)', fontSize: '14px', margin: 0 }}>{formatMontant(presTotal2024)} → {formatMontant(presTotal2025)}</p>
                      </div>
                      <div style={{ background: presentationLight ? '#0d1117' : 'rgba(0,0,0,0.2)', borderRadius: '16px', padding: '32px', textAlign: 'center' }}>
                        <p style={{ color: presentationLight ? 'rgba(255,255,255,0.6)' : 'rgba(255,255,255,0.5)', fontSize: '16px', margin: '0 0 16px' }}>Évolution dons</p>
                        <p style={{ color: presEvolDons >= 0 ? '#4caf50' : '#ff5252', fontSize: '52px', fontWeight: '700', margin: '0 0 8px' }}>{presEvolDons >= 0 ? '+' : ''}{presEvolDons}%</p>
                        <p style={{ color: presentationLight ? 'rgba(255,255,255,0.5)' : 'rgba(255,255,255,0.4)', fontSize: '14px', margin: 0 }}>{formatNumber(presDons2024)} → {formatNumber(presDons2025)}</p>
                      </div>
                      <div style={{ background: presentationLight ? '#0d1117' : 'rgba(0,0,0,0.2)', borderRadius: '16px', padding: '32px', textAlign: 'center' }}>
                        <p style={{ color: presentationLight ? 'rgba(255,255,255,0.6)' : 'rgba(255,255,255,0.5)', fontSize: '16px', margin: '0 0 16px' }}>Évolution don moyen</p>
                        <p style={{ color: evolDmMarche >= 0 ? '#4caf50' : '#ff5252', fontSize: '52px', fontWeight: '700', margin: '0 0 8px' }}>{evolDmMarche >= 0 ? '+' : ''}{evolDmMarche}%</p>
                        <p style={{ color: presentationLight ? 'rgba(255,255,255,0.5)' : 'rgba(255,255,255,0.4)', fontSize: '14px', margin: 0 }}>{Math.round(dm2024Total)} € → {Math.round(dm2025Total)} €</p>
                      </div>
                    </div>
                  </div>
                  
                  {/* TOP 5 PROGRESSIONS */}
                  {top5.length > 0 && (
                    <div style={{ background: presentationLight ? '#1a1f2e' : 'rgba(255,255,255,0.03)', borderRadius: '20px', padding: '40px', border: presentationLight ? 'none' : '1px solid rgba(255,255,255,0.06)', marginBottom: '40px' }}>
                      <h2 style={{ fontSize: '22px', marginBottom: '32px', color: '#ffc107' }}>🏆 Top 5 Progressions</h2>
                      <div style={{ display: 'flex', flexDirection: 'column', gap: '16px' }}>
                        {top5.map((a, i) => (
                          <div key={a.id} style={{ display: 'flex', alignItems: 'center', gap: '16px', background: presentationLight ? '#0d1117' : 'rgba(0,0,0,0.2)', borderRadius: '12px', padding: '16px 24px' }}>
                            <span style={{ fontSize: '24px', width: '40px' }}>{i === 0 ? '🥇' : i === 1 ? '🥈' : i === 2 ? '🥉' : `${i + 1}.`}</span>
                            <span style={{ flex: 1, fontSize: '16px', fontWeight: '500', color: presentationLight ? '#fff' : 'inherit' }}>{a.nom}</span>
                            <span style={{ color: a.evol >= 0 ? '#4caf50' : '#ff5252', fontSize: '24px', fontWeight: '700' }}>{a.evol >= 0 ? '+' : ''}{a.evol.toFixed(1)}%</span>
                          </div>
                        ))}
                      </div>
                    </div>
                  )}
                  
                  {/* ÉVOLUTION PAR SECTEUR */}
                  {filterCategorie === 'all' && statsByCategorie.length > 0 && (
                    <div style={{ background: presentationLight ? '#1a1f2e' : 'rgba(255,255,255,0.03)', borderRadius: '20px', padding: '40px', border: presentationLight ? 'none' : '1px solid rgba(255,255,255,0.06)' }}>
                      <h2 style={{ fontSize: '22px', marginBottom: '32px', color: '#00d9ff' }}>📈 Évolution par secteur</h2>
                      <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(150px, 1fr))', gap: '24px' }}>
                        {statsByCategorie.map((stat, i) => (
                          <div key={i} style={{ background: presentationLight ? '#0d1117' : 'rgba(0,0,0,0.2)', borderRadius: '16px', padding: '28px' }}>
                            <p style={{ fontSize: '18px', fontWeight: '600', margin: '0 0 12px', color: presentationLight ? '#fff' : 'inherit' }}>{stat.categorie}</p>
                            <p style={{ fontSize: '42px', fontWeight: '700', color: stat.evol >= 0 ? '#4caf50' : '#ff5252', margin: '0 0 8px' }}>{stat.evol >= 0 ? '+' : ''}{stat.evol.toFixed(1)}%</p>
                            <p style={{ fontSize: '14px', color: presentationLight ? 'rgba(255,255,255,0.5)' : 'rgba(255,255,255,0.5)', margin: 0 }}>{stat.count} association{stat.count > 1 ? 's' : ''}</p>
                          </div>
                        ))}
                      </div>
                    </div>
                  )}
                  
                  <div style={{ textAlign: 'center', marginTop: '60px', color: presentationLight ? 'rgba(0,0,0,0.3)' : 'rgba(255,255,255,0.3)', fontSize: '14px' }}>
                    <p>ComparAsso • Données {new Date().getFullYear()}</p>
                  </div>
                </>
              );
            })()}
          </div>
        </div>
      )}

      <header style={{ background: 'rgba(22,27,34,0.8)', borderBottom: '1px solid rgba(255,255,255,0.06)', padding: '12px 16px' }}>
        {/* Header Desktop */}
        <div className="header-desktop" style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
          <div style={{ display: 'flex', alignItems: 'center', gap: '12px' }}><span style={{ fontSize: '24px' }}>📊</span><span style={{ fontSize: '20px', fontWeight: '600', color: '#00d9ff' }}>ComparAsso</span></div>
          <div style={{ display: 'flex', alignItems: 'center', gap: '20px' }}>
            {activeTab === 'graphiques' && dashboardStep === 3 && (
              <>
                <button onClick={() => window.print()} className="no-print" style={{ background: 'linear-gradient(135deg, #4caf50 0%, #66bb6a 100%)', border: 'none', borderRadius: '8px', padding: '8px 16px', color: '#fff', fontSize: '13px', cursor: 'pointer', display: 'flex', alignItems: 'center', gap: '6px' }}>📄 PDF</button>
                <button onClick={() => setPresentationMode(true)} className="no-print" style={{ background: 'linear-gradient(135deg, #9c27b0 0%, #ba68c8 100%)', border: 'none', borderRadius: '8px', padding: '8px 16px', color: '#fff', fontSize: '13px', cursor: 'pointer', display: 'flex', alignItems: 'center', gap: '6px' }}>🎬 Présentation</button>
              </>
            )}
            <span style={{ background: isAdmin ? 'rgba(255,193,7,0.15)' : 'rgba(0,217,255,0.15)', color: isAdmin ? '#ffc107' : '#00d9ff', padding: '6px 14px', borderRadius: '20px', fontSize: '13px' }}>{isAdmin ? '👑 Ludo' : '👤 Utilisateur'}</span>
            <span style={{ color: 'rgba(255,255,255,0.7)', fontSize: '14px' }}>{currentUser.name}</span>
            <button onClick={handleLogout} style={{ background: 'rgba(255,255,255,0.05)', border: '1px solid rgba(255,255,255,0.1)', borderRadius: '8px', padding: '8px 16px', color: 'rgba(255,255,255,0.7)', fontSize: '13px', cursor: 'pointer' }}>Déconnexion</button>
          </div>
        </div>
        {/* Header Mobile */}
        <div className="header-mobile" style={{ display: 'none', justifyContent: 'space-between', alignItems: 'center' }}>
          <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}><span style={{ fontSize: '20px' }}>📊</span><span style={{ fontSize: '16px', fontWeight: '600', color: '#00d9ff' }}>ComparAsso</span></div>
          <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
            <span style={{ background: isAdmin ? 'rgba(255,193,7,0.15)' : 'rgba(0,217,255,0.15)', color: isAdmin ? '#ffc107' : '#00d9ff', padding: '4px 10px', borderRadius: '20px', fontSize: '11px' }}>{isAdmin ? '👑' : '👤'}</span>
            <button onClick={handleLogout} style={{ background: 'rgba(255,255,255,0.05)', border: '1px solid rgba(255,255,255,0.1)', borderRadius: '8px', padding: '6px 12px', color: 'rgba(255,255,255,0.7)', fontSize: '12px', cursor: 'pointer' }}>Sortir</button>
          </div>
        </div>
      </header>

      {/* Navigation Mobile */}
      <div className="mobile-nav" style={{ display: 'none', background: 'rgba(22,27,34,0.5)', padding: '8px', gap: '4px', overflowX: 'auto', borderBottom: '1px solid rgba(255,255,255,0.06)' }}>
        {[{ id: 'graphiques', label: 'Dashboard', icon: '📈' }, { id: 'benchmark', label: 'Position', icon: '🎯' }, { id: 'projections', label: 'Projections', icon: '🔮' }, { id: 'import', label: 'Créer', icon: '📸' }, { id: 'associations', label: 'Assos', icon: '🏢' }].map(item => (
          <button key={item.id} onClick={() => { setActiveTab(item.id); if (item.id === 'associations') setFilterCategorie('all'); }} style={{ padding: '8px 12px', background: activeTab === item.id ? 'rgba(0,217,255,0.15)' : 'transparent', border: 'none', borderRadius: '8px', color: activeTab === item.id ? '#00d9ff' : 'rgba(255,255,255,0.6)', fontSize: '12px', cursor: 'pointer', whiteSpace: 'nowrap', display: 'flex', alignItems: 'center', gap: '6px' }}><span>{item.icon}</span>{item.label}</button>
        ))}
        {isAdmin && <button onClick={resetData} style={{ padding: '8px 12px', background: 'rgba(255,82,82,0.1)', border: 'none', borderRadius: '8px', color: '#ff5252', fontSize: '12px', cursor: 'pointer', whiteSpace: 'nowrap' }}>🔄</button>}
      </div>

      <div style={{ display: 'flex' }}>
        <nav className="desktop-nav" style={{ width: '240px', background: 'rgba(22,27,34,0.5)', borderRight: '1px solid rgba(255,255,255,0.06)', padding: '24px 16px', minHeight: 'calc(100vh - 73px)' }}>
          {[{ id: 'graphiques', label: 'Tableau de bord', icon: '📈' }, { id: 'benchmark', label: 'Positionnement marché', icon: '🎯' }, { id: 'projections', label: 'Projections', icon: '🔮' }, { id: 'import', label: 'Créer mon benchmark', icon: '📸' }, { id: 'addstats', label: 'Ajouter des stats', icon: '➕' }, { id: 'associations', label: 'Associations', icon: '🏢' }].map(item => (
            <button key={item.id} onClick={() => { setActiveTab(item.id); if (item.id === 'associations') setFilterCategorie('all'); }} style={{ width: '100%', padding: '12px 16px', background: activeTab === item.id ? 'rgba(0,217,255,0.1)' : 'transparent', border: 'none', borderRadius: '10px', color: activeTab === item.id ? '#00d9ff' : 'rgba(255,255,255,0.6)', fontSize: '14px', cursor: 'pointer', display: 'flex', alignItems: 'center', gap: '12px', marginBottom: '4px', textAlign: 'left' }}><span>{item.icon}</span>{item.label}</button>
          ))}
          <button onClick={resetData} style={{ width: '100%', padding: '12px 16px', background: 'rgba(255,82,82,0.1)', border: '1px solid rgba(255,82,82,0.2)', borderRadius: '10px', color: '#ff5252', fontSize: '14px', cursor: 'pointer', display: isAdmin ? 'flex' : 'none', alignItems: 'center', gap: '12px', marginTop: '24px', textAlign: 'left' }}><span>🔄</span>Réinitialiser</button>
        </nav>

        <main className="main-content" style={{ flex: 1, padding: '32px', maxWidth: '1200px', width: '100%' }}>
          {activeTab !== 'associations' && activeTab !== 'graphiques' && activeTab !== 'addstats' && activeTab !== 'projections' && activeTab !== 'benchmark' && activeTab !== 'import' && (
            <div style={{ display: 'flex', gap: '16px', marginBottom: '28px', flexWrap: 'wrap' }}>
              <select value={filterCategorie} onChange={(e) => setFilterCategorie(e.target.value)} style={{ padding: '10px 16px', background: 'rgba(255,255,255,0.05)', border: '1px solid rgba(255,255,255,0.1)', borderRadius: '8px', color: '#fff', fontSize: '14px', cursor: 'pointer', flex: '1', minWidth: '150px' }}>
                <option value="all">Tous secteurs</option>
                {CATEGORIES.map(cat => <option key={cat} value={cat}>{cat}</option>)}
              </select>
            </div>
          )}

          {activeTab === 'import' && (
            <>
              {/* ÉTAPES */}
              <div style={{ display: 'flex', gap: '8px', marginBottom: '32px' }}>
                {[{ step: 1, label: 'Type campagne' }, { step: 2, label: 'Méthode' }, { step: 3, label: 'Saisie' }, { step: 4, label: 'Benchmark' }].map(s => (
                  <div key={s.step} style={{ flex: 1, textAlign: 'center' }}>
                    <div style={{ 
                      width: '36px', height: '36px', borderRadius: '50%', 
                      background: importStep >= s.step ? 'linear-gradient(135deg, #00d9ff, #0099ff)' : 'rgba(255,255,255,0.1)', 
                      display: 'flex', alignItems: 'center', justifyContent: 'center', 
                      margin: '0 auto 8px', fontSize: '14px', fontWeight: '700',
                      color: importStep >= s.step ? '#fff' : 'rgba(255,255,255,0.4)'
                    }}>{s.step}</div>
                    <p style={{ fontSize: '12px', color: importStep >= s.step ? '#00d9ff' : 'rgba(255,255,255,0.4)' }}>{s.label}</p>
                  </div>
                ))}
              </div>

              {/* ÉTAPE 1 : CHOIX DU TYPE DE CAMPAGNE (gros blocs) */}
              {importStep === 1 && (
                <div style={{ textAlign: 'center', padding: '20px' }}>
                  <h1 style={{ fontSize: '28px', fontWeight: '700', marginBottom: '12px', color: '#fff' }}>📸 Créer mon benchmark</h1>
                  <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '16px', marginBottom: '40px' }}>Quel type de campagne souhaitez-vous analyser ?</p>
                  
                  <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(280px, 1fr))', gap: '24px', maxWidth: '1000px', margin: '0 auto' }}>
                    {/* Bloc FA */}
                    <button 
                      onClick={() => { setImportBenchmarkType('fa'); setImportStep(2); }}
                      style={{ background: 'linear-gradient(135deg, rgba(255,152,0,0.15) 0%, rgba(255,193,7,0.1) 100%)', border: '2px solid rgba(255,152,0,0.3)', borderRadius: '20px', padding: '40px 30px', cursor: 'pointer', transition: 'all 0.3s ease', textAlign: 'center' }}
                      onMouseOver={(e) => { e.currentTarget.style.transform = 'translateY(-8px)'; e.currentTarget.style.boxShadow = '0 20px 40px rgba(255,152,0,0.2)'; }}
                      onMouseOut={(e) => { e.currentTarget.style.transform = 'translateY(0)'; e.currentTarget.style.boxShadow = 'none'; }}
                    >
                      <div style={{ fontSize: '48px', marginBottom: '16px' }}>🎄</div>
                      <h3 style={{ color: '#ffb74d', fontSize: '22px', fontWeight: '700', margin: '0 0 8px' }}>Fin d'année</h3>
                      <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '14px', margin: 0 }}>Campagne FA 2025 vs 2024</p>
                    </button>
                    
                    {/* Bloc IFI */}
                    <button 
                      onClick={() => { setImportBenchmarkType('ifi'); setImportStep(2); }}
                      style={{ background: 'linear-gradient(135deg, rgba(156,39,176,0.15) 0%, rgba(103,58,183,0.1) 100%)', border: '2px solid rgba(156,39,176,0.3)', borderRadius: '20px', padding: '40px 30px', cursor: 'pointer', transition: 'all 0.3s ease', textAlign: 'center' }}
                      onMouseOver={(e) => { e.currentTarget.style.transform = 'translateY(-8px)'; e.currentTarget.style.boxShadow = '0 20px 40px rgba(156,39,176,0.2)'; }}
                      onMouseOut={(e) => { e.currentTarget.style.transform = 'translateY(0)'; e.currentTarget.style.boxShadow = 'none'; }}
                    >
                      <div style={{ fontSize: '48px', marginBottom: '16px' }}>💎</div>
                      <h3 style={{ color: '#ce93d8', fontSize: '22px', fontWeight: '700', margin: '0 0 8px' }}>IFI</h3>
                      <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '14px', margin: 0 }}>Campagne IFI 2025 vs 2024</p>
                    </button>
                    
                    {/* Bloc Annuelle */}
                    <button 
                      onClick={() => { setImportBenchmarkType('annuelle'); setImportStep(2); }}
                      style={{ background: 'linear-gradient(135deg, rgba(76,175,80,0.15) 0%, rgba(129,199,132,0.1) 100%)', border: '2px solid rgba(76,175,80,0.3)', borderRadius: '20px', padding: '40px 30px', cursor: 'pointer', transition: 'all 0.3s ease', textAlign: 'center' }}
                      onMouseOver={(e) => { e.currentTarget.style.transform = 'translateY(-8px)'; e.currentTarget.style.boxShadow = '0 20px 40px rgba(76,175,80,0.2)'; }}
                      onMouseOut={(e) => { e.currentTarget.style.transform = 'translateY(0)'; e.currentTarget.style.boxShadow = 'none'; }}
                    >
                      <div style={{ fontSize: '48px', marginBottom: '16px' }}>📅</div>
                      <h3 style={{ color: '#81c784', fontSize: '22px', fontWeight: '700', margin: '0 0 8px' }}>Annuelle</h3>
                      <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '14px', margin: 0 }}>Collecte annuelle 2025 vs 2024</p>
                    </button>
                  </div>
                </div>
              )}

              {/* ÉTAPE 2 : CHOIX MÉTHODE */}
              {importStep === 2 && (
                <>
                  <div style={{ display: 'flex', alignItems: 'center', gap: '16px', marginBottom: '24px' }}>
                    <button onClick={() => { setImportStep(1); setImportBenchmarkType(''); }} style={{ background: 'rgba(255,255,255,0.1)', border: 'none', borderRadius: '10px', padding: '10px 16px', color: '#fff', fontSize: '14px', cursor: 'pointer' }}>← Retour</button>
                    <span style={{ background: importBenchmarkType === 'fa' ? 'rgba(255,152,0,0.2)' : importBenchmarkType === 'ifi' ? 'rgba(156,39,176,0.2)' : 'rgba(76,175,80,0.2)', color: importBenchmarkType === 'fa' ? '#ffb74d' : importBenchmarkType === 'ifi' ? '#ce93d8' : '#81c784', padding: '8px 16px', borderRadius: '20px', fontSize: '14px', fontWeight: '600' }}>
                      {importBenchmarkType === 'fa' ? '🎄 Fin d\'année' : importBenchmarkType === 'ifi' ? '💎 IFI' : '📅 Annuelle'}
                    </span>
                  </div>

                  <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(280px, 1fr))', gap: '24px' }}>
                    {/* Option Image */}
                    <div style={{ background: 'rgba(255,255,255,0.03)', borderRadius: '16px', padding: '32px', border: '2px dashed rgba(0,217,255,0.3)', textAlign: 'center' }}>
                      <div style={{ fontSize: '48px', marginBottom: '16px' }}>📷</div>
                      <h3 style={{ fontSize: '18px', marginBottom: '8px' }}>Import par image</h3>
                      <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '13px', marginBottom: '12px' }}>Uploadez une capture d'écran et l'IA extrait les données</p>
                      
                      {/* Consigne */}
                        <div style={{ background: 'rgba(255,193,7,0.1)', border: '1px solid rgba(255,193,7,0.2)', borderRadius: '8px', padding: '12px', marginBottom: '20px', textAlign: 'left' }}>
                          <p style={{ color: '#ffc107', fontSize: '11px', fontWeight: '600', margin: '0 0 6px' }}>📋 Données requises dans l'image :</p>
                          <p style={{ color: 'rgba(255,255,255,0.6)', fontSize: '11px', margin: '0 0 4px' }}>• Collecte 2024 + Nombre de dons 2024</p>
                          <p style={{ color: 'rgba(255,255,255,0.6)', fontSize: '11px', margin: '0 0 8px' }}>• Collecte 2025 + Nombre de dons 2025</p>
                          <p style={{ color: 'rgba(255,255,255,0.4)', fontSize: '10px', margin: '0 0 8px', fontStyle: 'italic' }}>💡 Nom des assos et secteur : modifiables après • Don moyen : calculé auto</p>
                          <a href="https://sallitucludo.github.io/testludo/image.png" target="_blank" rel="noopener noreferrer" style={{ color: '#00d9ff', fontSize: '11px', textDecoration: 'none' }}>👁️ Voir l'exemple d'image à insérer</a>
                        </div>
                        
                        {!importImagePreview ? (
                          <label style={{ display: 'inline-block', padding: '12px 24px', background: 'linear-gradient(135deg, #00d9ff, #0099ff)', borderRadius: '10px', color: '#fff', fontWeight: '600', cursor: 'pointer' }}>
                            Choisir une image
                            <input type="file" accept="image/*" onChange={(e) => { handleImageUpload(e); setImportMode('image'); }} style={{ display: 'none' }} />
                          </label>
                        ) : (
                          <>
                            <img src={importImagePreview} alt="Preview" style={{ maxWidth: '100%', maxHeight: '150px', borderRadius: '8px', marginBottom: '16px' }} />
                            <div style={{ display: 'flex', gap: '8px', justifyContent: 'center' }}>
                              <button onClick={resetImport} style={{ padding: '10px 16px', background: 'rgba(255,255,255,0.1)', border: 'none', borderRadius: '6px', color: '#fff', cursor: 'pointer', fontSize: '12px' }}>Changer</button>
                              <button onClick={analyzeImage} disabled={importLoading} style={{ padding: '10px 16px', background: 'linear-gradient(135deg, #00d9ff, #0099ff)', border: 'none', borderRadius: '6px', color: '#fff', fontWeight: '600', cursor: 'pointer', fontSize: '12px' }}>
                                {importLoading ? `⏳ Analyse en cours... ${analyzeTimer}s` : '🔍 Analyser'}
                              </button>
                            </div>
                            {importLoading && (
                              <div style={{ marginTop: '16px' }}>
                                <div style={{ background: 'rgba(0,217,255,0.1)', borderRadius: '8px', padding: '12px' }}>
                                  <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'center', gap: '8px' }}>
                                    <div style={{ width: '16px', height: '16px', border: '2px solid #00d9ff', borderTopColor: 'transparent', borderRadius: '50%', animation: 'spin 1s linear infinite' }}></div>
                                    <span style={{ color: '#00d9ff', fontSize: '13px' }}>L'IA analyse votre image...</span>
                                  </div>
                                  <p style={{ color: 'rgba(255,255,255,0.4)', fontSize: '11px', margin: '8px 0 0', textAlign: 'center' }}>
                                    {analyzeTimer < 5 ? 'Lecture du tableau...' : analyzeTimer < 15 ? 'Extraction des données...' : analyzeTimer < 25 ? 'Conversion des montants...' : 'Finalisation...'}
                                  </p>
                                </div>
                              </div>
                            )}
                          </>
                        )}
                        {importError && <p style={{ color: '#ff5252', marginTop: '12px', fontSize: '12px' }}>{importError}</p>}
                      </div>

                      {/* Option Manuelle */}
                      <div style={{ background: 'rgba(255,255,255,0.03)', borderRadius: '16px', padding: '32px', border: '1px solid rgba(255,255,255,0.1)', textAlign: 'center' }}>
                        <div style={{ fontSize: '48px', marginBottom: '16px' }}>✏️</div>
                        <h3 style={{ fontSize: '18px', marginBottom: '8px' }}>Saisie manuelle</h3>
                        <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '13px', marginBottom: '20px' }}>Entrez vos données directement</p>
                        
                        <div style={{ marginBottom: '16px' }}>
                          <label style={{ display: 'block', color: 'rgba(255,255,255,0.6)', fontSize: '12px', marginBottom: '8px' }}>Combien d'associations ?</label>
                          <select value={nbAssos} onChange={(e) => setNbAssos(parseInt(e.target.value))} style={{ padding: '12px 20px', background: 'rgba(255,255,255,0.05)', border: '1px solid rgba(255,255,255,0.15)', borderRadius: '8px', color: '#fff', fontSize: '16px', cursor: 'pointer', width: '100px' }}>
                            {[...Array(20)].map((_, i) => <option key={i+1} value={i+1}>{i+1}</option>)}
                          </select>
                        </div>
                        
                        <button onClick={() => initManualAssos(nbAssos)} style={{ padding: '12px 24px', background: 'linear-gradient(135deg, #4caf50, #66bb6a)', border: 'none', borderRadius: '10px', color: '#fff', fontWeight: '600', cursor: 'pointer' }}>
                          Continuer avec {nbAssos} asso{nbAssos > 1 ? 's' : ''}
                        </button>
                      </div>
                    </div>
                </>
              )}

              {/* ÉTAPE 3 : SAISIE DONNÉES (mode image) */}
              {importStep === 3 && importMode === 'image' && importedData && (
                <div style={{ background: 'rgba(255,255,255,0.03)', borderRadius: '16px', padding: '24px', border: '1px solid rgba(255,255,255,0.06)' }}>
                  <h3 style={{ fontSize: '16px', marginBottom: '20px', color: '#4caf50' }}>✅ Données extraites - Vérifiez et corrigez si nécessaire</h3>
                  
                  <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(200px, 1fr))', gap: '16px', marginBottom: '24px' }}>
                    <div>
                      <label style={{ display: 'block', color: 'rgba(255,255,255,0.6)', fontSize: '12px', marginBottom: '6px' }}>Nom de l'association</label>
                      <input type="text" value={importedData.nom} onChange={(e) => setImportedData({...importedData, nom: e.target.value})} style={{ width: '100%', padding: '12px', background: 'rgba(255,255,255,0.05)', border: '1px solid rgba(255,255,255,0.1)', borderRadius: '8px', color: '#fff', fontSize: '14px' }} />
                    </div>
                  </div>

                  <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(150px, 1fr))', gap: '16px', marginBottom: '24px' }}>
                    <div>
                      <label style={{ display: 'block', color: '#00d9ff', fontSize: '12px', marginBottom: '6px' }}>Collecte 2024</label>
                      <input type="text" value={importedData.collecte2024 ? formatNumber(importedData.collecte2024) + ' €' : ''} onChange={(e) => setImportedData({...importedData, collecte2024: parseInt(e.target.value.replace(/[^\d]/g, '')) || 0})} style={{ width: '100%', padding: '12px', background: 'rgba(0,217,255,0.1)', border: '1px solid rgba(0,217,255,0.3)', borderRadius: '8px', color: '#fff', fontSize: '14px' }} />
                    </div>
                    <div>
                      <label style={{ display: 'block', color: '#00d9ff', fontSize: '12px', marginBottom: '6px' }}>Nb dons 2024</label>
                      <input type="text" value={importedData.dons2024 ? formatNumber(importedData.dons2024) : ''} onChange={(e) => setImportedData({...importedData, dons2024: parseInt(e.target.value.replace(/[^\d]/g, '')) || 0})} style={{ width: '100%', padding: '12px', background: 'rgba(0,217,255,0.1)', border: '1px solid rgba(0,217,255,0.3)', borderRadius: '8px', color: '#fff', fontSize: '14px' }} />
                    </div>
                    <div>
                      <label style={{ display: 'block', color: '#4caf50', fontSize: '12px', marginBottom: '6px' }}>Collecte 2025</label>
                      <input type="text" value={importedData.collecte2025 ? formatNumber(importedData.collecte2025) + ' €' : ''} onChange={(e) => setImportedData({...importedData, collecte2025: parseInt(e.target.value.replace(/[^\d]/g, '')) || 0})} style={{ width: '100%', padding: '12px', background: 'rgba(76,175,80,0.1)', border: '1px solid rgba(76,175,80,0.3)', borderRadius: '8px', color: '#fff', fontSize: '14px' }} />
                    </div>
                    <div>
                      <label style={{ display: 'block', color: '#4caf50', fontSize: '12px', marginBottom: '6px' }}>Nb dons 2025</label>
                      <input type="text" value={importedData.dons2025 ? formatNumber(importedData.dons2025) : ''} onChange={(e) => setImportedData({...importedData, dons2025: parseInt(e.target.value.replace(/[^\d]/g, '')) || 0})} style={{ width: '100%', padding: '12px', background: 'rgba(76,175,80,0.1)', border: '1px solid rgba(76,175,80,0.3)', borderRadius: '8px', color: '#fff', fontSize: '14px' }} />
                    </div>
                  </div>

                  <div style={{ display: 'flex', gap: '12px', justifyContent: 'flex-end' }}>
                    <button onClick={resetImport} style={{ padding: '12px 24px', background: 'rgba(255,255,255,0.1)', border: '1px solid rgba(255,255,255,0.2)', borderRadius: '8px', color: '#fff', cursor: 'pointer' }}>Recommencer</button>
                    <button onClick={() => setImportStep(4)} style={{ padding: '12px 24px', background: 'linear-gradient(135deg, #4caf50, #66bb6a)', border: 'none', borderRadius: '8px', color: '#fff', fontWeight: '600', cursor: 'pointer' }}>Générer le benchmark →</button>
                  </div>
                </div>
              )}

              {/* ÉTAPE 3 : SAISIE DONNÉES (mode manuel multi-assos) */}
              {importStep === 3 && importMode === 'manual' && (
                <div style={{ background: 'rgba(255,255,255,0.03)', borderRadius: '16px', padding: '24px', border: '1px solid rgba(255,255,255,0.06)' }}>
                  <h3 style={{ fontSize: '16px', marginBottom: '20px' }}>📝 Saisissez les données de vos {multiAssosData.length} association{multiAssosData.length > 1 ? 's' : ''}</h3>
                  
                  {multiAssosData.map((asso, index) => (
                    <div key={asso.id} style={{ background: 'rgba(0,0,0,0.2)', borderRadius: '12px', padding: '20px', marginBottom: '16px', border: '1px solid rgba(255,255,255,0.06)' }}>
                      <div style={{ display: 'flex', alignItems: 'center', gap: '12px', marginBottom: '16px', flexWrap: 'wrap' }}>
                        <span style={{ background: 'linear-gradient(135deg, #00d9ff, #0099ff)', width: '28px', height: '28px', borderRadius: '50%', display: 'flex', alignItems: 'center', justifyContent: 'center', fontSize: '12px', fontWeight: '700' }}>{index + 1}</span>
                        <input 
                          type="text" 
                          placeholder="Nom de l'association" 
                          value={asso.nom} 
                          onChange={(e) => updateAssoData(index, 'nom', e.target.value)}
                          style={{ flex: 1, minWidth: '150px', padding: '10px 14px', background: 'rgba(255,255,255,0.05)', border: '1px solid rgba(255,255,255,0.1)', borderRadius: '8px', color: '#fff', fontSize: '14px', fontWeight: '500' }} 
                        />
                        <select 
                          value={asso.secteur} 
                          onChange={(e) => updateAssoData(index, 'secteur', e.target.value)}
                          style={{ padding: '10px 14px', background: 'rgba(255,255,255,0.05)', border: '1px solid rgba(255,255,255,0.1)', borderRadius: '8px', color: '#fff', fontSize: '13px', cursor: 'pointer' }}
                        >
                          {CATEGORIES.map(cat => <option key={cat} value={cat}>{cat}</option>)}
                        </select>
                      </div>
                      
                      <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(140px, 1fr))', gap: '12px' }}>
                        <div>
                          <label style={{ display: 'block', color: '#00d9ff', fontSize: '11px', marginBottom: '4px' }}>Collecte 2024</label>
                          <input type="text" inputMode="numeric" pattern="[0-9]*" onKeyDown={onlyNumbers} placeholder="0 €" value={asso.collecte2024 ? formatNumber(asso.collecte2024) + ' €' : ''} onChange={(e) => updateAssoData(index, 'collecte2024', e.target.value.replace(/[^\d]/g, ''))} style={{ width: '100%', padding: '10px', background: 'rgba(0,217,255,0.1)', border: '1px solid rgba(0,217,255,0.3)', borderRadius: '6px', color: '#fff', fontSize: '13px' }} />
                        </div>
                        <div>
                          <label style={{ display: 'block', color: '#00d9ff', fontSize: '11px', marginBottom: '4px' }}>Nb dons 2024</label>
                          <input type="text" inputMode="numeric" pattern="[0-9]*" onKeyDown={onlyNumbers} placeholder="0" value={asso.dons2024 ? formatNumber(asso.dons2024) : ''} onChange={(e) => updateAssoData(index, 'dons2024', e.target.value.replace(/[^\d]/g, ''))} style={{ width: '100%', padding: '10px', background: 'rgba(0,217,255,0.1)', border: '1px solid rgba(0,217,255,0.3)', borderRadius: '6px', color: '#fff', fontSize: '13px' }} />
                        </div>
                        <div>
                          <label style={{ display: 'block', color: '#4caf50', fontSize: '11px', marginBottom: '4px' }}>Collecte 2025</label>
                          <input type="text" inputMode="numeric" pattern="[0-9]*" onKeyDown={onlyNumbers} placeholder="0 €" value={asso.collecte2025 ? formatNumber(asso.collecte2025) + ' €' : ''} onChange={(e) => updateAssoData(index, 'collecte2025', e.target.value.replace(/[^\d]/g, ''))} style={{ width: '100%', padding: '10px', background: 'rgba(76,175,80,0.1)', border: '1px solid rgba(76,175,80,0.3)', borderRadius: '6px', color: '#fff', fontSize: '13px' }} />
                        </div>
                        <div>
                          <label style={{ display: 'block', color: '#4caf50', fontSize: '11px', marginBottom: '4px' }}>Nb dons 2025</label>
                          <input type="text" inputMode="numeric" pattern="[0-9]*" onKeyDown={onlyNumbers} placeholder="0" value={asso.dons2025 ? formatNumber(asso.dons2025) : ''} onChange={(e) => updateAssoData(index, 'dons2025', e.target.value.replace(/[^\d]/g, ''))} style={{ width: '100%', padding: '10px', background: 'rgba(76,175,80,0.1)', border: '1px solid rgba(76,175,80,0.3)', borderRadius: '6px', color: '#fff', fontSize: '13px' }} />
                        </div>
                      </div>
                    </div>
                  ))}

                  <div style={{ display: 'flex', gap: '12px', justifyContent: 'flex-end' }}>
                    <button onClick={resetImport} style={{ padding: '12px 24px', background: 'rgba(255,255,255,0.1)', border: '1px solid rgba(255,255,255,0.2)', borderRadius: '8px', color: '#fff', cursor: 'pointer' }}>Recommencer</button>
                    <button onClick={() => setImportStep(4)} style={{ padding: '12px 24px', background: 'linear-gradient(135deg, #4caf50, #66bb6a)', border: 'none', borderRadius: '8px', color: '#fff', fontWeight: '600', cursor: 'pointer' }}>Générer le benchmark →</button>
                  </div>
                </div>
              )}

              {/* ÉTAPE 4 : BENCHMARK (mode image - 1 asso) */}
              {importStep === 4 && importMode === 'image' && importedData && (
                <>
                  <div style={{ background: 'linear-gradient(135deg, rgba(0,217,255,0.1), rgba(0,153,255,0.05))', borderRadius: '16px', padding: '24px', border: '1px solid rgba(0,217,255,0.2)', marginBottom: '24px' }}>
                    <h3 style={{ fontSize: '20px', margin: '0 0 16px' }}>📊 {importedData.nom || 'Votre association'}</h3>
                  </div>

                  {(() => {
                    const evolCollecte = importedData.collecte2024 > 0 ? ((importedData.collecte2025 - importedData.collecte2024) / importedData.collecte2024 * 100) : 0;
                    const evolDons = importedData.dons2024 > 0 ? ((importedData.dons2025 - importedData.dons2024) / importedData.dons2024 * 100) : 0;
                    const dm2024 = importedData.dons2024 > 0 ? importedData.collecte2024 / importedData.dons2024 : 0;
                    const dm2025 = importedData.dons2025 > 0 ? importedData.collecte2025 / importedData.dons2025 : 0;
                    const evolDm = dm2024 > 0 ? ((dm2025 - dm2024) / dm2024 * 100) : 0;

                    return (
                      <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(280px, 1fr))', gap: '20px', marginBottom: '24px' }}>
                        <div style={{ background: 'rgba(255,255,255,0.03)', borderRadius: '16px', padding: '24px', border: '1px solid rgba(255,255,255,0.06)' }}>
                          <div style={{ display: 'flex', alignItems: 'center', gap: '12px', marginBottom: '20px' }}>
                            <div style={{ width: '48px', height: '48px', background: 'rgba(0,217,255,0.15)', borderRadius: '12px', display: 'flex', alignItems: 'center', justifyContent: 'center', fontSize: '24px' }}>💰</div>
                            <div>
                              <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '12px', margin: '0 0 2px' }}>ÉVOLUTION COLLECTE</p>
                              <p style={{ color: evolCollecte >= 0 ? '#4caf50' : '#ff5252', fontSize: '28px', fontWeight: '700', margin: 0 }}>{evolCollecte >= 0 ? '+' : ''}{evolCollecte.toFixed(1)}%</p>
                            </div>
                          </div>
                          <div style={{ display: 'flex', justifyContent: 'space-between', padding: '12px', background: 'rgba(0,0,0,0.2)', borderRadius: '8px' }}>
                            <div style={{ textAlign: 'center' }}><p style={{ color: 'rgba(255,255,255,0.4)', fontSize: '10px', margin: '0 0 4px' }}>2024</p><p style={{ color: '#00d9ff', fontSize: '14px', fontWeight: '600', margin: 0 }}>{formatMontant(importedData.collecte2024)}</p></div>
                            <div style={{ color: 'rgba(255,255,255,0.3)', display: 'flex', alignItems: 'center' }}>→</div>
                            <div style={{ textAlign: 'center' }}><p style={{ color: 'rgba(255,255,255,0.4)', fontSize: '10px', margin: '0 0 4px' }}>2025</p><p style={{ color: '#4caf50', fontSize: '14px', fontWeight: '600', margin: 0 }}>{formatMontant(importedData.collecte2025)}</p></div>
                          </div>
                        </div>

                        <div style={{ background: 'rgba(255,255,255,0.03)', borderRadius: '16px', padding: '24px', border: '1px solid rgba(255,255,255,0.06)' }}>
                          <div style={{ display: 'flex', alignItems: 'center', gap: '12px', marginBottom: '20px' }}>
                            <div style={{ width: '48px', height: '48px', background: 'rgba(255,193,7,0.15)', borderRadius: '12px', display: 'flex', alignItems: 'center', justifyContent: 'center', fontSize: '24px' }}>🎁</div>
                            <div>
                              <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '12px', margin: '0 0 2px' }}>ÉVOLUTION NOMBRE DE DONS</p>
                              <p style={{ color: evolDons >= 0 ? '#4caf50' : '#ff5252', fontSize: '28px', fontWeight: '700', margin: 0 }}>{evolDons >= 0 ? '+' : ''}{evolDons.toFixed(1)}%</p>
                            </div>
                          </div>
                          <div style={{ display: 'flex', justifyContent: 'space-between', padding: '12px', background: 'rgba(0,0,0,0.2)', borderRadius: '8px' }}>
                            <div style={{ textAlign: 'center' }}><p style={{ color: 'rgba(255,255,255,0.4)', fontSize: '10px', margin: '0 0 4px' }}>2024</p><p style={{ color: '#ffc107', fontSize: '14px', fontWeight: '600', margin: 0 }}>{formatNumber(importedData.dons2024)} dons</p></div>
                            <div style={{ color: 'rgba(255,255,255,0.3)', display: 'flex', alignItems: 'center' }}>→</div>
                            <div style={{ textAlign: 'center' }}><p style={{ color: 'rgba(255,255,255,0.4)', fontSize: '10px', margin: '0 0 4px' }}>2025</p><p style={{ color: '#4caf50', fontSize: '14px', fontWeight: '600', margin: 0 }}>{formatNumber(importedData.dons2025)} dons</p></div>
                          </div>
                        </div>

                        <div style={{ background: 'rgba(255,255,255,0.03)', borderRadius: '16px', padding: '24px', border: '1px solid rgba(255,255,255,0.06)' }}>
                          <div style={{ display: 'flex', alignItems: 'center', gap: '12px', marginBottom: '20px' }}>
                            <div style={{ width: '48px', height: '48px', background: 'rgba(186,104,200,0.15)', borderRadius: '12px', display: 'flex', alignItems: 'center', justifyContent: 'center', fontSize: '24px' }}>📈</div>
                            <div>
                              <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '12px', margin: '0 0 2px' }}>ÉVOLUTION DON MOYEN</p>
                              <p style={{ color: evolDm >= 0 ? '#4caf50' : '#ff5252', fontSize: '28px', fontWeight: '700', margin: 0 }}>{evolDm >= 0 ? '+' : ''}{evolDm.toFixed(1)}%</p>
                            </div>
                          </div>
                          <div style={{ display: 'flex', justifyContent: 'space-between', padding: '12px', background: 'rgba(0,0,0,0.2)', borderRadius: '8px' }}>
                            <div style={{ textAlign: 'center' }}><p style={{ color: 'rgba(255,255,255,0.4)', fontSize: '10px', margin: '0 0 4px' }}>2024</p><p style={{ color: '#ba68c8', fontSize: '14px', fontWeight: '600', margin: 0 }}>{Math.round(dm2024)} €</p></div>
                            <div style={{ color: 'rgba(255,255,255,0.3)', display: 'flex', alignItems: 'center' }}>→</div>
                            <div style={{ textAlign: 'center' }}><p style={{ color: 'rgba(255,255,255,0.4)', fontSize: '10px', margin: '0 0 4px' }}>2025</p><p style={{ color: '#4caf50', fontSize: '14px', fontWeight: '600', margin: 0 }}>{Math.round(dm2025)} €</p></div>
                          </div>
                        </div>
                      </div>
                    );
                  })()}

                  <button onClick={resetImport} style={{ padding: '14px 28px', background: 'rgba(255,255,255,0.1)', border: '1px solid rgba(255,255,255,0.2)', borderRadius: '10px', color: '#fff', cursor: 'pointer' }}>🔄 Nouvelle analyse</button>
                </>
              )}

              {/* ÉTAPE 4 : BENCHMARK (mode manuel - MOYENNES) */}
              {importStep === 4 && importMode === 'manual' && (
                <>
                  {(() => {
                    // Calcul des évolutions pour chaque asso
                    const evolutions = multiAssosData.map(asso => {
                      const c2024 = parseInt(asso.collecte2024) || 0;
                      const c2025 = parseInt(asso.collecte2025) || 0;
                      const d2024 = parseInt(asso.dons2024) || 0;
                      const d2025 = parseInt(asso.dons2025) || 0;
                      const evolCollecte = c2024 > 0 ? ((c2025 - c2024) / c2024 * 100) : null;
                      const evolDons = d2024 > 0 ? ((d2025 - d2024) / d2024 * 100) : null;
                      const dm2024 = d2024 > 0 ? c2024 / d2024 : 0;
                      const dm2025 = d2025 > 0 ? c2025 / d2025 : 0;
                      const evolDm = dm2024 > 0 ? ((dm2025 - dm2024) / dm2024 * 100) : null;
                      return { ...asso, evolCollecte, evolDons, evolDm };
                    });

                    // Calcul des moyennes globales (en ignorant les null)
                    const validCollecte = evolutions.filter(e => e.evolCollecte !== null);
                    const validDons = evolutions.filter(e => e.evolDons !== null);
                    const validDm = evolutions.filter(e => e.evolDm !== null);

                    const moyCollecte = validCollecte.length > 0 ? validCollecte.reduce((s, e) => s + e.evolCollecte, 0) / validCollecte.length : 0;
                    const moyDons = validDons.length > 0 ? validDons.reduce((s, e) => s + e.evolDons, 0) / validDons.length : 0;
                    const moyDm = validDm.length > 0 ? validDm.reduce((s, e) => s + e.evolDm, 0) / validDm.length : 0;

                    // Totaux globaux
                    const totalC2024 = multiAssosData.reduce((s, a) => s + (parseInt(a.collecte2024) || 0), 0);
                    const totalC2025 = multiAssosData.reduce((s, a) => s + (parseInt(a.collecte2025) || 0), 0);
                    const totalD2024 = multiAssosData.reduce((s, a) => s + (parseInt(a.dons2024) || 0), 0);
                    const totalD2025 = multiAssosData.reduce((s, a) => s + (parseInt(a.dons2025) || 0), 0);

                    // Benchmark par secteur
                    const secteurs = [...new Set(multiAssosData.map(a => a.secteur))];
                    const benchmarkBySecteur = secteurs.map(secteur => {
                      const assosInSecteur = evolutions.filter(a => a.secteur === secteur);
                      const validC = assosInSecteur.filter(e => e.evolCollecte !== null);
                      const validD = assosInSecteur.filter(e => e.evolDons !== null);
                      const validDM = assosInSecteur.filter(e => e.evolDm !== null);
                      return {
                        secteur,
                        count: assosInSecteur.length,
                        moyCollecte: validC.length > 0 ? validC.reduce((s, e) => s + e.evolCollecte, 0) / validC.length : 0,
                        moyDons: validD.length > 0 ? validD.reduce((s, e) => s + e.evolDons, 0) / validD.length : 0,
                        moyDm: validDM.length > 0 ? validDM.reduce((s, e) => s + e.evolDm, 0) / validDM.length : 0
                      };
                    });

                    const benchmarkTypeLabel = importBenchmarkType === 'ifi' ? 'Campagne IFI' : importBenchmarkType === 'fa' ? 'Campagne FA' : 'Collecte annuelle';

                    return (
                      <>
                        {/* BENCHMARK GLOBAL */}
                        <div style={{ background: 'linear-gradient(135deg, rgba(0,217,255,0.1), rgba(0,153,255,0.05))', borderRadius: '16px', padding: '24px', border: '1px solid rgba(0,217,255,0.2)', marginBottom: '24px' }}>
                          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-start', flexWrap: 'wrap', gap: '12px' }}>
                            <div>
                              <h3 style={{ fontSize: '20px', margin: '0 0 8px' }}>📊 Benchmark global</h3>
                              <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '14px', margin: 0 }}>Moyenne calculée sur {multiAssosData.length} association{multiAssosData.length > 1 ? 's' : ''}</p>
                            </div>
                            <span style={{ background: 'rgba(0,217,255,0.2)', color: '#00d9ff', padding: '8px 16px', borderRadius: '8px', fontSize: '13px', fontWeight: '600' }}>{benchmarkTypeLabel}</span>
                          </div>
                        </div>

                        {/* LES 3 MOYENNES GLOBALES */}
                        <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(280px, 1fr))', gap: '20px', marginBottom: '32px' }}>
                          {/* Évolution moyenne Collecte */}
                          <div style={{ position: 'relative' }}>
                            <div id="kpi-collecte" style={{ background: 'rgba(255,255,255,0.03)', borderRadius: '16px', padding: '24px', border: '1px solid rgba(255,255,255,0.06)' }}>
                              <div style={{ display: 'flex', alignItems: 'center', gap: '12px', marginBottom: '20px' }}>
                                <div style={{ width: '56px', height: '56px', background: 'rgba(0,217,255,0.15)', borderRadius: '14px', display: 'flex', alignItems: 'center', justifyContent: 'center', fontSize: '28px' }}>💰</div>
                                <div>
                                  <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '12px', margin: '0 0 4px' }}>ÉVOLUTION MOYENNE COLLECTE</p>
                                  <p style={{ color: moyCollecte >= 0 ? '#4caf50' : '#ff5252', fontSize: '36px', fontWeight: '700', margin: 0 }}>{moyCollecte >= 0 ? '+' : ''}{moyCollecte.toFixed(1)}%</p>
                                </div>
                              </div>
                              <div style={{ display: 'flex', justifyContent: 'space-between', padding: '12px', background: 'rgba(0,0,0,0.2)', borderRadius: '8px' }}>
                                <div style={{ textAlign: 'center' }}>
                                  <p style={{ color: 'rgba(255,255,255,0.4)', fontSize: '10px', margin: '0 0 4px' }}>Total 2024</p>
                                  <p style={{ color: '#00d9ff', fontSize: '14px', fontWeight: '600', margin: 0 }}>{formatMontant(totalC2024)}</p>
                                </div>
                                <div style={{ color: 'rgba(255,255,255,0.3)', display: 'flex', alignItems: 'center' }}>→</div>
                                <div style={{ textAlign: 'center' }}>
                                  <p style={{ color: 'rgba(255,255,255,0.4)', fontSize: '10px', margin: '0 0 4px' }}>Total 2025</p>
                                  <p style={{ color: '#4caf50', fontSize: '14px', fontWeight: '600', margin: 0 }}>{formatMontant(totalC2025)}</p>
                                </div>
                              </div>
                            </div>
                            <div style={{ position: 'absolute', top: '8px', right: '8px', display: 'flex', gap: '4px' }}>
                              <button onClick={() => copyBlockAsImage('kpi-collecte')} title="Copier l'image" style={{ width: '28px', height: '28px', background: 'rgba(0,0,0,0.4)', border: 'none', borderRadius: '6px', color: '#fff', cursor: 'pointer', fontSize: '12px', display: 'flex', alignItems: 'center', justifyContent: 'center' }}>📋</button>
                              <button onClick={() => downloadBlockAsImage('kpi-collecte', 'benchmark-collecte')} title="Télécharger l'image" style={{ width: '28px', height: '28px', background: 'rgba(0,0,0,0.4)', border: 'none', borderRadius: '6px', color: '#fff', cursor: 'pointer', fontSize: '12px', display: 'flex', alignItems: 'center', justifyContent: 'center' }}>⬇️</button>
                            </div>
                          </div>

                          {/* Évolution moyenne Nombre de dons */}
                          <div style={{ position: 'relative' }}>
                            <div id="kpi-dons" style={{ background: 'rgba(255,255,255,0.03)', borderRadius: '16px', padding: '24px', border: '1px solid rgba(255,255,255,0.06)' }}>
                              <div style={{ display: 'flex', alignItems: 'center', gap: '12px', marginBottom: '20px' }}>
                                <div style={{ width: '56px', height: '56px', background: 'rgba(255,193,7,0.15)', borderRadius: '14px', display: 'flex', alignItems: 'center', justifyContent: 'center', fontSize: '28px' }}>🎁</div>
                                <div>
                                  <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '12px', margin: '0 0 4px' }}>ÉVOLUTION MOYENNE NB DONS</p>
                                  <p style={{ color: moyDons >= 0 ? '#4caf50' : '#ff5252', fontSize: '36px', fontWeight: '700', margin: 0 }}>{moyDons >= 0 ? '+' : ''}{moyDons.toFixed(1)}%</p>
                                </div>
                              </div>
                              <div style={{ display: 'flex', justifyContent: 'space-between', padding: '12px', background: 'rgba(0,0,0,0.2)', borderRadius: '8px' }}>
                                <div style={{ textAlign: 'center' }}>
                                  <p style={{ color: 'rgba(255,255,255,0.4)', fontSize: '10px', margin: '0 0 4px' }}>Total 2024</p>
                                  <p style={{ color: '#ffc107', fontSize: '14px', fontWeight: '600', margin: 0 }}>{formatNumber(totalD2024)} dons</p>
                                </div>
                                <div style={{ color: 'rgba(255,255,255,0.3)', display: 'flex', alignItems: 'center' }}>→</div>
                                <div style={{ textAlign: 'center' }}>
                                  <p style={{ color: 'rgba(255,255,255,0.4)', fontSize: '10px', margin: '0 0 4px' }}>Total 2025</p>
                                  <p style={{ color: '#4caf50', fontSize: '14px', fontWeight: '600', margin: 0 }}>{formatNumber(totalD2025)} dons</p>
                                </div>
                              </div>
                            </div>
                            <div style={{ position: 'absolute', top: '8px', right: '8px', display: 'flex', gap: '4px' }}>
                              <button onClick={() => copyBlockAsImage('kpi-dons')} title="Copier l'image" style={{ width: '28px', height: '28px', background: 'rgba(0,0,0,0.4)', border: 'none', borderRadius: '6px', color: '#fff', cursor: 'pointer', fontSize: '12px', display: 'flex', alignItems: 'center', justifyContent: 'center' }}>📋</button>
                              <button onClick={() => downloadBlockAsImage('kpi-dons', 'benchmark-dons')} title="Télécharger l'image" style={{ width: '28px', height: '28px', background: 'rgba(0,0,0,0.4)', border: 'none', borderRadius: '6px', color: '#fff', cursor: 'pointer', fontSize: '12px', display: 'flex', alignItems: 'center', justifyContent: 'center' }}>⬇️</button>
                            </div>
                          </div>

                          {/* Évolution moyenne Don moyen */}
                          <div style={{ position: 'relative' }}>
                            <div id="kpi-donmoyen" style={{ background: 'rgba(255,255,255,0.03)', borderRadius: '16px', padding: '24px', border: '1px solid rgba(255,255,255,0.06)' }}>
                              <div style={{ display: 'flex', alignItems: 'center', gap: '12px', marginBottom: '20px' }}>
                                <div style={{ width: '56px', height: '56px', background: 'rgba(186,104,200,0.15)', borderRadius: '14px', display: 'flex', alignItems: 'center', justifyContent: 'center', fontSize: '28px' }}>📈</div>
                                <div>
                                <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '12px', margin: '0 0 4px' }}>ÉVOLUTION MOYENNE DON MOYEN</p>
                                <p style={{ color: moyDm >= 0 ? '#4caf50' : '#ff5252', fontSize: '36px', fontWeight: '700', margin: 0 }}>{moyDm >= 0 ? '+' : ''}{moyDm.toFixed(1)}%</p>
                              </div>
                            </div>
                            <div style={{ display: 'flex', justifyContent: 'space-between', padding: '12px', background: 'rgba(0,0,0,0.2)', borderRadius: '8px' }}>
                              <div style={{ textAlign: 'center' }}>
                                <p style={{ color: 'rgba(255,255,255,0.4)', fontSize: '10px', margin: '0 0 4px' }}>Moy. 2024</p>
                                <p style={{ color: '#ba68c8', fontSize: '14px', fontWeight: '600', margin: 0 }}>{totalD2024 > 0 ? Math.round(totalC2024 / totalD2024) : 0} €</p>
                              </div>
                              <div style={{ color: 'rgba(255,255,255,0.3)', display: 'flex', alignItems: 'center' }}>→</div>
                              <div style={{ textAlign: 'center' }}>
                                <p style={{ color: 'rgba(255,255,255,0.4)', fontSize: '10px', margin: '0 0 4px' }}>Moy. 2025</p>
                                <p style={{ color: '#4caf50', fontSize: '14px', fontWeight: '600', margin: 0 }}>{totalD2025 > 0 ? Math.round(totalC2025 / totalD2025) : 0} €</p>
                              </div>
                            </div>
                            </div>
                            <div style={{ position: 'absolute', top: '8px', right: '8px', display: 'flex', gap: '4px' }}>
                              <button onClick={() => copyBlockAsImage('kpi-donmoyen')} title="Copier l'image" style={{ width: '28px', height: '28px', background: 'rgba(0,0,0,0.4)', border: 'none', borderRadius: '6px', color: '#fff', cursor: 'pointer', fontSize: '12px', display: 'flex', alignItems: 'center', justifyContent: 'center' }}>📋</button>
                              <button onClick={() => downloadBlockAsImage('kpi-donmoyen', 'benchmark-donmoyen')} title="Télécharger l'image" style={{ width: '28px', height: '28px', background: 'rgba(0,0,0,0.4)', border: 'none', borderRadius: '6px', color: '#fff', cursor: 'pointer', fontSize: '12px', display: 'flex', alignItems: 'center', justifyContent: 'center' }}>⬇️</button>
                            </div>
                          </div>
                        </div>

                        {/* BENCHMARK PAR SECTEUR */}
                        {secteurs.length > 1 && (
                          <>
                            <div style={{ background: 'linear-gradient(135deg, rgba(255,193,7,0.1), rgba(255,152,0,0.05))', borderRadius: '16px', padding: '24px', border: '1px solid rgba(255,193,7,0.2)', marginBottom: '24px' }}>
                              <h3 style={{ fontSize: '20px', margin: '0 0 8px', color: '#ffc107' }}>📂 Benchmark par secteur</h3>
                              <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '14px', margin: 0 }}>{secteurs.length} secteurs identifiés</p>
                            </div>

                            <div style={{ display: 'flex', flexDirection: 'column', gap: '16px', marginBottom: '24px' }}>
                              {benchmarkBySecteur.sort((a, b) => b.moyCollecte - a.moyCollecte).map((s, i) => (
                                <div key={s.secteur} style={{ background: 'rgba(255,255,255,0.03)', borderRadius: '12px', padding: '20px', border: '1px solid rgba(255,255,255,0.06)' }}>
                                  <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '16px' }}>
                                    <div style={{ display: 'flex', alignItems: 'center', gap: '12px' }}>
                                      <span style={{ background: 'rgba(255,193,7,0.15)', color: '#ffc107', width: '28px', height: '28px', borderRadius: '6px', display: 'flex', alignItems: 'center', justifyContent: 'center', fontSize: '12px', fontWeight: '700' }}>{i + 1}</span>
                                      <h4 style={{ fontSize: '16px', margin: 0 }}>{s.secteur}</h4>
                                    </div>
                                    <span style={{ background: 'rgba(255,255,255,0.1)', padding: '4px 10px', borderRadius: '12px', fontSize: '12px', color: 'rgba(255,255,255,0.6)' }}>{s.count} asso{s.count > 1 ? 's' : ''}</span>
                                  </div>
                                  
                                  <div style={{ display: 'grid', gridTemplateColumns: 'repeat(3, 1fr)', gap: '12px' }}>
                                    <div style={{ background: 'rgba(0,0,0,0.2)', borderRadius: '8px', padding: '12px', textAlign: 'center' }}>
                                      <p style={{ color: 'rgba(255,255,255,0.4)', fontSize: '10px', margin: '0 0 4px' }}>💰 Collecte</p>
                                      <p style={{ color: s.moyCollecte >= 0 ? '#4caf50' : '#ff5252', fontSize: '20px', fontWeight: '700', margin: 0 }}>{s.moyCollecte >= 0 ? '+' : ''}{s.moyCollecte.toFixed(1)}%</p>
                                    </div>
                                    <div style={{ background: 'rgba(0,0,0,0.2)', borderRadius: '8px', padding: '12px', textAlign: 'center' }}>
                                      <p style={{ color: 'rgba(255,255,255,0.4)', fontSize: '10px', margin: '0 0 4px' }}>🎁 Nb dons</p>
                                      <p style={{ color: s.moyDons >= 0 ? '#4caf50' : '#ff5252', fontSize: '20px', fontWeight: '700', margin: 0 }}>{s.moyDons >= 0 ? '+' : ''}{s.moyDons.toFixed(1)}%</p>
                                    </div>
                                    <div style={{ background: 'rgba(0,0,0,0.2)', borderRadius: '8px', padding: '12px', textAlign: 'center' }}>
                                      <p style={{ color: 'rgba(255,255,255,0.4)', fontSize: '10px', margin: '0 0 4px' }}>📈 Don moy.</p>
                                      <p style={{ color: s.moyDm >= 0 ? '#4caf50' : '#ff5252', fontSize: '20px', fontWeight: '700', margin: 0 }}>{s.moyDm >= 0 ? '+' : ''}{s.moyDm.toFixed(1)}%</p>
                                    </div>
                                  </div>
                                </div>
                              ))}
                            </div>
                          </>
                        )}
                      </>
                    );
                  })()}

                  <div style={{ display: 'flex', gap: '12px', flexWrap: 'wrap', marginBottom: '40px' }}>
                    <button onClick={resetImport} style={{ padding: '14px 28px', background: 'rgba(255,255,255,0.1)', border: '1px solid rgba(255,255,255,0.2)', borderRadius: '10px', color: '#fff', cursor: 'pointer' }}>🔄 Nouvelle analyse</button>
                    <button onClick={() => {
                      // Calcul des stats pour sauvegarde
                      const evolutions = multiAssosData.map(asso => {
                        const c2024 = parseInt(asso.collecte2024) || 0;
                        const c2025 = parseInt(asso.collecte2025) || 0;
                        const d2024 = parseInt(asso.dons2024) || 0;
                        const d2025 = parseInt(asso.dons2025) || 0;
                        const evolCollecte = c2024 > 0 ? ((c2025 - c2024) / c2024 * 100) : null;
                        const evolDons = d2024 > 0 ? ((d2025 - d2024) / d2024 * 100) : null;
                        const dm2024 = d2024 > 0 ? c2024 / d2024 : 0;
                        const dm2025 = d2025 > 0 ? c2025 / d2025 : 0;
                        const evolDm = dm2024 > 0 ? ((dm2025 - dm2024) / dm2024 * 100) : null;
                        return { ...asso, evolCollecte, evolDons, evolDm };
                      });
                      const validC = evolutions.filter(e => e.evolCollecte !== null);
                      const validD = evolutions.filter(e => e.evolDons !== null);
                      const validDM = evolutions.filter(e => e.evolDm !== null);
                      const secteurs = [...new Set(multiAssosData.map(a => a.secteur))];
                      const benchmarkBySecteur = secteurs.map(secteur => {
                        const assosInSecteur = evolutions.filter(a => a.secteur === secteur);
                        const vC = assosInSecteur.filter(e => e.evolCollecte !== null);
                        const vD = assosInSecteur.filter(e => e.evolDons !== null);
                        const vDM = assosInSecteur.filter(e => e.evolDm !== null);
                        return {
                          secteur,
                          count: assosInSecteur.length,
                          moyCollecte: vC.length > 0 ? vC.reduce((s, e) => s + e.evolCollecte, 0) / vC.length : 0,
                          moyDons: vD.length > 0 ? vD.reduce((s, e) => s + e.evolDons, 0) / vD.length : 0,
                          moyDm: vDM.length > 0 ? vDM.reduce((s, e) => s + e.evolDm, 0) / vDM.length : 0
                        };
                      });
                      saveBenchmark({
                        type: importBenchmarkType,
                        nbAssos: multiAssosData.length,
                        moyCollecte: validC.length > 0 ? validC.reduce((s, e) => s + e.evolCollecte, 0) / validC.length : 0,
                        moyDons: validD.length > 0 ? validD.reduce((s, e) => s + e.evolDons, 0) / validD.length : 0,
                        moyDm: validDM.length > 0 ? validDM.reduce((s, e) => s + e.evolDm, 0) / validDM.length : 0,
                        secteurs: benchmarkBySecteur,
                        assos: multiAssosData.map(a => ({ nom: a.nom, secteur: a.secteur })),
                        fullAssosData: multiAssosData
                      });
                      alert('✅ Benchmark et associations sauvegardés !');
                    }} style={{ padding: '14px 28px', background: 'linear-gradient(135deg, #4caf50, #66bb6a)', border: 'none', borderRadius: '10px', color: '#fff', fontWeight: '600', cursor: 'pointer' }}>💾 Sauvegarder ce benchmark</button>
                  </div>
                </>
              )}

              {/* HISTORIQUE DES BENCHMARKS (Firebase) */}
              <div style={{ marginTop: '40px', paddingTop: '32px', borderTop: '1px solid rgba(255,255,255,0.1)' }}>
                <div style={{ display: 'flex', alignItems: 'center', gap: '12px', marginBottom: '20px' }}>
                  <h3 style={{ fontSize: '18px', margin: 0, color: 'rgba(255,255,255,0.7)' }}>📚 Historique des benchmarks {benchmarkHistory.length > 0 && `(${benchmarkHistory.length})`}</h3>
                  <span style={{ background: 'rgba(255,152,0,0.15)', color: '#ffb74d', padding: '4px 10px', borderRadius: '6px', fontSize: '10px', fontWeight: '600' }}>🔥 Firebase</span>
                </div>
                
                {benchmarkLoading ? (
                  <div style={{ textAlign: 'center', padding: '40px', color: 'rgba(255,255,255,0.5)' }}>
                    <div style={{ width: '24px', height: '24px', border: '2px solid #00d9ff', borderTopColor: 'transparent', borderRadius: '50%', animation: 'spin 1s linear infinite', margin: '0 auto 12px' }}></div>
                    Chargement des benchmarks...
                  </div>
                ) : benchmarkHistory.length === 0 ? (
                  <div style={{ textAlign: 'center', padding: '40px', color: 'rgba(255,255,255,0.4)' }}>
                    <p style={{ fontSize: '14px' }}>Aucun benchmark sauvegardé</p>
                    <p style={{ fontSize: '12px' }}>Créez votre premier benchmark ci-dessus !</p>
                  </div>
                ) : (
                  <div style={{ display: 'flex', flexDirection: 'column', gap: '12px' }}>
                    {benchmarkHistory.map(bench => (
                      <div key={bench.id} style={{ background: 'rgba(255,255,255,0.03)', borderRadius: '12px', padding: '16px', border: '1px solid rgba(255,255,255,0.06)' }}>
                        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-start', marginBottom: '12px' }}>
                          <div>
                            <div style={{ display: 'flex', alignItems: 'center', gap: '8px', marginBottom: '4px' }}>
                              <p style={{ fontSize: '14px', fontWeight: '600', margin: 0 }}>
                                {new Date(bench.date).toLocaleDateString('fr-FR', { day: '2-digit', month: 'short', year: 'numeric', hour: '2-digit', minute: '2-digit' })}
                              </p>
                              {bench.type && (
                                <span style={{ background: bench.type === 'ifi' ? 'rgba(156,39,176,0.2)' : bench.type === 'fa' ? 'rgba(255,152,0,0.2)' : 'rgba(76,175,80,0.2)', color: bench.type === 'ifi' ? '#ce93d8' : bench.type === 'fa' ? '#ffb74d' : '#81c784', padding: '2px 8px', borderRadius: '4px', fontSize: '10px', fontWeight: '600' }}>
                                  {bench.type === 'ifi' ? 'IFI' : bench.type === 'fa' ? 'FA' : 'Annuelle'}
                                </span>
                              )}
                            </div>
                            <p style={{ fontSize: '12px', color: 'rgba(255,255,255,0.5)', margin: 0 }}>
                              Par {bench.user} • {bench.nbAssos} association{bench.nbAssos > 1 ? 's' : ''}
                            </p>
                          </div>
                          <div style={{ display: 'flex', gap: '8px' }}>
                            <button onClick={() => setShowBenchmarkDetail(showBenchmarkDetail === bench.id ? null : bench.id)} style={{ padding: '6px 12px', background: 'rgba(0,217,255,0.1)', border: '1px solid rgba(0,217,255,0.3)', borderRadius: '6px', color: '#00d9ff', fontSize: '12px', cursor: 'pointer' }}>
                              {showBenchmarkDetail === bench.id ? '▲ Masquer' : '▼ Détails'}
                            </button>
                            {isAdmin && (
                              <button onClick={() => deleteBenchmark(bench.id)} style={{ padding: '6px 12px', background: 'rgba(255,82,82,0.1)', border: '1px solid rgba(255,82,82,0.3)', borderRadius: '6px', color: '#ff5252', fontSize: '12px', cursor: 'pointer' }}>🗑️</button>
                            )}
                          </div>
                        </div>
                        
                        {/* Mini KPIs */}
                        <div style={{ display: 'grid', gridTemplateColumns: 'repeat(3, 1fr)', gap: '8px' }}>
                          <div style={{ background: 'rgba(0,0,0,0.2)', borderRadius: '8px', padding: '10px', textAlign: 'center' }}>
                            <p style={{ color: 'rgba(255,255,255,0.4)', fontSize: '10px', margin: '0 0 2px' }}>💰 Collecte</p>
                            <p style={{ color: bench.moyCollecte >= 0 ? '#4caf50' : '#ff5252', fontSize: '16px', fontWeight: '700', margin: 0 }}>{bench.moyCollecte >= 0 ? '+' : ''}{bench.moyCollecte.toFixed(1)}%</p>
                          </div>
                          <div style={{ background: 'rgba(0,0,0,0.2)', borderRadius: '8px', padding: '10px', textAlign: 'center' }}>
                            <p style={{ color: 'rgba(255,255,255,0.4)', fontSize: '10px', margin: '0 0 2px' }}>🎁 Dons</p>
                            <p style={{ color: bench.moyDons >= 0 ? '#4caf50' : '#ff5252', fontSize: '16px', fontWeight: '700', margin: 0 }}>{bench.moyDons >= 0 ? '+' : ''}{bench.moyDons.toFixed(1)}%</p>
                          </div>
                          <div style={{ background: 'rgba(0,0,0,0.2)', borderRadius: '8px', padding: '10px', textAlign: 'center' }}>
                            <p style={{ color: 'rgba(255,255,255,0.4)', fontSize: '10px', margin: '0 0 2px' }}>📈 Don moy.</p>
                            <p style={{ color: bench.moyDm >= 0 ? '#4caf50' : '#ff5252', fontSize: '16px', fontWeight: '700', margin: 0 }}>{bench.moyDm >= 0 ? '+' : ''}{bench.moyDm.toFixed(1)}%</p>
                          </div>
                        </div>

                        {/* Détails (si ouvert) */}
                        {showBenchmarkDetail === bench.id && (
                          <div style={{ marginTop: '16px', paddingTop: '16px', borderTop: '1px solid rgba(255,255,255,0.1)' }}>
                            {bench.secteurs && bench.secteurs.length > 1 && (
                              <>
                                <p style={{ fontSize: '12px', fontWeight: '600', color: '#ffc107', marginBottom: '8px' }}>Par secteur :</p>
                                <div style={{ display: 'flex', flexWrap: 'wrap', gap: '8px', marginBottom: '12px' }}>
                                  {bench.secteurs.map(s => (
                                    <span key={s.secteur} style={{ background: 'rgba(255,193,7,0.1)', border: '1px solid rgba(255,193,7,0.2)', padding: '4px 10px', borderRadius: '6px', fontSize: '11px' }}>
                                      {s.secteur}: <span style={{ color: s.moyCollecte >= 0 ? '#4caf50' : '#ff5252', fontWeight: '600' }}>{s.moyCollecte >= 0 ? '+' : ''}{s.moyCollecte.toFixed(1)}%</span>
                                    </span>
                                  ))}
                                </div>
                              </>
                            )}
                            {bench.assos && bench.assos.length > 0 && (
                              <>
                                <p style={{ fontSize: '12px', fontWeight: '600', color: 'rgba(255,255,255,0.5)', marginBottom: '8px' }}>Associations :</p>
                                <p style={{ fontSize: '11px', color: 'rgba(255,255,255,0.4)', margin: 0 }}>
                                  {bench.assos.map(a => a.nom || 'Sans nom').join(' • ')}
                                </p>
                              </>
                            )}
                          </div>
                        )}
                      </div>
                    ))}
                  </div>
                )}
              </div>
            </>
          )}

          {/* ONGLET AJOUTER DES STATS */}
          {activeTab === 'addstats' && (
            <>
              {/* Indicateur d'étapes */}
              <div style={{ display: 'flex', gap: '8px', marginBottom: '32px' }}>
                {[{ step: 1, label: 'Campagne' }, { step: 2, label: 'Période' }, { step: 3, label: 'Méthode' }, { step: 4, label: 'Saisie' }].map(s => (
                  <div key={s.step} style={{ flex: 1, textAlign: 'center' }}>
                    <div style={{ 
                      width: '36px', height: '36px', borderRadius: '50%', 
                      background: addStatsStep >= s.step ? 'linear-gradient(135deg, #4caf50, #8bc34a)' : 'rgba(255,255,255,0.1)', 
                      display: 'flex', alignItems: 'center', justifyContent: 'center', 
                      margin: '0 auto 8px', fontSize: '14px', fontWeight: '700',
                      color: addStatsStep >= s.step ? '#fff' : 'rgba(255,255,255,0.4)'
                    }}>{s.step}</div>
                    <p style={{ fontSize: '12px', color: addStatsStep >= s.step ? '#4caf50' : 'rgba(255,255,255,0.4)' }}>{s.label}</p>
                  </div>
                ))}
              </div>

              {/* ÉTAPE 1 : Choix du type de campagne */}
              {addStatsStep === 1 && (
                <div style={{ textAlign: 'center', padding: '20px' }}>
                  <h1 style={{ fontSize: '28px', fontWeight: '700', marginBottom: '12px', color: '#fff' }}>➕ Ajouter des stats</h1>
                  <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '16px', marginBottom: '40px' }}>Pour quelle campagne souhaitez-vous ajouter des données ?</p>
                  
                  <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(280px, 1fr))', gap: '24px', maxWidth: '1000px', margin: '0 auto' }}>
                    {/* Bloc FA */}
                    <button 
                      onClick={() => { setAddStatsCampagne('fa'); setAddStatsStep(2); setAddStatsPeriode('2025vs2024'); setAddStatsExtraYears([]); }}
                      style={{ background: 'linear-gradient(135deg, rgba(255,152,0,0.15) 0%, rgba(255,193,7,0.1) 100%)', border: '2px solid rgba(255,152,0,0.3)', borderRadius: '20px', padding: '40px 30px', cursor: 'pointer', transition: 'all 0.3s ease', textAlign: 'center' }}
                      onMouseOver={(e) => { e.currentTarget.style.transform = 'translateY(-8px)'; e.currentTarget.style.boxShadow = '0 20px 40px rgba(255,152,0,0.2)'; }}
                      onMouseOut={(e) => { e.currentTarget.style.transform = 'translateY(0)'; e.currentTarget.style.boxShadow = 'none'; }}
                    >
                      <div style={{ fontSize: '48px', marginBottom: '16px' }}>🎄</div>
                      <h3 style={{ color: '#ffb74d', fontSize: '22px', fontWeight: '700', margin: '0 0 8px' }}>Fin d'année</h3>
                      <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '14px', margin: 0 }}>Campagne FA</p>
                    </button>
                    
                    {/* Bloc IFI */}
                    <button 
                      onClick={() => { setAddStatsCampagne('ifi'); setAddStatsStep(2); setAddStatsPeriode('2025vs2024'); setAddStatsExtraYears([]); }}
                      style={{ background: 'linear-gradient(135deg, rgba(156,39,176,0.15) 0%, rgba(103,58,183,0.1) 100%)', border: '2px solid rgba(156,39,176,0.3)', borderRadius: '20px', padding: '40px 30px', cursor: 'pointer', transition: 'all 0.3s ease', textAlign: 'center' }}
                      onMouseOver={(e) => { e.currentTarget.style.transform = 'translateY(-8px)'; e.currentTarget.style.boxShadow = '0 20px 40px rgba(156,39,176,0.2)'; }}
                      onMouseOut={(e) => { e.currentTarget.style.transform = 'translateY(0)'; e.currentTarget.style.boxShadow = 'none'; }}
                    >
                      <div style={{ fontSize: '48px', marginBottom: '16px' }}>💎</div>
                      <h3 style={{ color: '#ce93d8', fontSize: '22px', fontWeight: '700', margin: '0 0 8px' }}>IFI</h3>
                      <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '14px', margin: 0 }}>Campagne IFI</p>
                    </button>
                    
                    {/* Bloc Annuelle */}
                    <button 
                      onClick={() => { setAddStatsCampagne('annuelle'); setAddStatsStep(2); setAddStatsPeriode('2025vs2024'); setAddStatsExtraYears([]); }}
                      style={{ background: 'linear-gradient(135deg, rgba(76,175,80,0.15) 0%, rgba(129,199,132,0.1) 100%)', border: '2px solid rgba(76,175,80,0.3)', borderRadius: '20px', padding: '40px 30px', cursor: 'pointer', transition: 'all 0.3s ease', textAlign: 'center' }}
                      onMouseOver={(e) => { e.currentTarget.style.transform = 'translateY(-8px)'; e.currentTarget.style.boxShadow = '0 20px 40px rgba(76,175,80,0.2)'; }}
                      onMouseOut={(e) => { e.currentTarget.style.transform = 'translateY(0)'; e.currentTarget.style.boxShadow = 'none'; }}
                    >
                      <div style={{ fontSize: '48px', marginBottom: '16px' }}>📅</div>
                      <h3 style={{ color: '#81c784', fontSize: '22px', fontWeight: '700', margin: '0 0 8px' }}>Annuelle</h3>
                      <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '14px', margin: 0 }}>Collecte annuelle</p>
                    </button>
                  </div>
                </div>
              )}

              {/* ÉTAPE 2 : Choix de la période */}
              {addStatsStep === 2 && (
                <div style={{ textAlign: 'center', padding: '20px' }}>
                  <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'center', gap: '16px', marginBottom: '32px' }}>
                    <button onClick={() => { setAddStatsStep(1); setAddStatsCampagne(''); }} style={{ background: 'rgba(255,255,255,0.1)', border: 'none', borderRadius: '10px', padding: '10px 16px', color: '#fff', fontSize: '14px', cursor: 'pointer' }}>← Retour</button>
                    <span style={{ background: addStatsCampagne === 'fa' ? 'rgba(255,152,0,0.2)' : addStatsCampagne === 'ifi' ? 'rgba(156,39,176,0.2)' : 'rgba(76,175,80,0.2)', color: addStatsCampagne === 'fa' ? '#ffb74d' : addStatsCampagne === 'ifi' ? '#ce93d8' : '#81c784', padding: '8px 16px', borderRadius: '20px', fontSize: '14px', fontWeight: '600' }}>
                      {addStatsCampagne === 'fa' ? '🎄 Fin d\'année' : addStatsCampagne === 'ifi' ? '💎 IFI' : '📅 Annuelle'}
                    </span>
                  </div>
                  
                  <h2 style={{ fontSize: '24px', fontWeight: '700', marginBottom: '12px', color: '#fff' }}>📅 Quelle année ?</h2>
                  <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '14px', marginBottom: '32px' }}>Sélectionnez l'année principale pour laquelle vous souhaitez ajouter des données</p>
                  
                  <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(200px, 1fr))', gap: '16px', maxWidth: '900px', margin: '0 auto' }}>
                    {/* 2025 */}
                    <button 
                      onClick={() => { setAddStatsPeriode('2025'); setAddStatsExtraYears([]); setAddStatsStep(3); }}
                      style={{ background: 'linear-gradient(135deg, rgba(76,175,80,0.15) 0%, rgba(129,199,132,0.1) 100%)', border: '2px solid rgba(76,175,80,0.3)', borderRadius: '16px', padding: '24px 20px', cursor: 'pointer', transition: 'all 0.3s ease', textAlign: 'center' }}
                      onMouseOver={(e) => { e.currentTarget.style.transform = 'translateY(-5px)'; e.currentTarget.style.boxShadow = '0 15px 30px rgba(76,175,80,0.2)'; }}
                      onMouseOut={(e) => { e.currentTarget.style.transform = 'translateY(0)'; e.currentTarget.style.boxShadow = 'none'; }}
                    >
                      <div style={{ fontSize: '32px', marginBottom: '10px' }}>📈</div>
                      <h3 style={{ color: '#81c784', fontSize: '18px', fontWeight: '700', margin: '0 0 4px' }}>2025</h3>
                      <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '12px', margin: 0 }}>Année en cours</p>
                    </button>
                    
                    {/* 2024 */}
                    <button 
                      onClick={() => { setAddStatsPeriode('2024'); setAddStatsExtraYears([]); setAddStatsStep(3); }}
                      style={{ background: 'linear-gradient(135deg, rgba(0,217,255,0.15) 0%, rgba(0,153,255,0.1) 100%)', border: '2px solid rgba(0,217,255,0.3)', borderRadius: '16px', padding: '24px 20px', cursor: 'pointer', transition: 'all 0.3s ease', textAlign: 'center' }}
                      onMouseOver={(e) => { e.currentTarget.style.transform = 'translateY(-5px)'; e.currentTarget.style.boxShadow = '0 15px 30px rgba(0,217,255,0.2)'; }}
                      onMouseOut={(e) => { e.currentTarget.style.transform = 'translateY(0)'; e.currentTarget.style.boxShadow = 'none'; }}
                    >
                      <div style={{ fontSize: '32px', marginBottom: '10px' }}>📊</div>
                      <h3 style={{ color: '#00d9ff', fontSize: '18px', fontWeight: '700', margin: '0 0 4px' }}>2024</h3>
                      <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '12px', margin: 0 }}>Année précédente</p>
                    </button>
                    
                    {/* 2023 */}
                    <button 
                      onClick={() => { setAddStatsPeriode('2023'); setAddStatsExtraYears([]); setAddStatsStep(3); }}
                      style={{ background: 'linear-gradient(135deg, rgba(255,193,7,0.15) 0%, rgba(255,152,0,0.1) 100%)', border: '2px solid rgba(255,193,7,0.3)', borderRadius: '16px', padding: '24px 20px', cursor: 'pointer', transition: 'all 0.3s ease', textAlign: 'center' }}
                      onMouseOver={(e) => { e.currentTarget.style.transform = 'translateY(-5px)'; e.currentTarget.style.boxShadow = '0 15px 30px rgba(255,193,7,0.2)'; }}
                      onMouseOut={(e) => { e.currentTarget.style.transform = 'translateY(0)'; e.currentTarget.style.boxShadow = 'none'; }}
                    >
                      <div style={{ fontSize: '32px', marginBottom: '10px' }}>📁</div>
                      <h3 style={{ color: '#ffc107', fontSize: '18px', fontWeight: '700', margin: '0 0 4px' }}>2023</h3>
                      <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '12px', margin: 0 }}>Historique</p>
                    </button>
                    
                    {/* 2022 */}
                    <button 
                      onClick={() => { setAddStatsPeriode('2022'); setAddStatsExtraYears([]); setAddStatsStep(3); }}
                      style={{ background: 'linear-gradient(135deg, rgba(156,39,176,0.15) 0%, rgba(103,58,183,0.1) 100%)', border: '2px solid rgba(156,39,176,0.3)', borderRadius: '16px', padding: '24px 20px', cursor: 'pointer', transition: 'all 0.3s ease', textAlign: 'center' }}
                      onMouseOver={(e) => { e.currentTarget.style.transform = 'translateY(-5px)'; e.currentTarget.style.boxShadow = '0 15px 30px rgba(156,39,176,0.2)'; }}
                      onMouseOut={(e) => { e.currentTarget.style.transform = 'translateY(0)'; e.currentTarget.style.boxShadow = 'none'; }}
                    >
                      <div style={{ fontSize: '32px', marginBottom: '10px' }}>📂</div>
                      <h3 style={{ color: '#ce93d8', fontSize: '18px', fontWeight: '700', margin: '0 0 4px' }}>2022</h3>
                      <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '12px', margin: 0 }}>Historique</p>
                    </button>
                  </div>
                </div>
              )}

              {/* ÉTAPE 3 : Choix de la méthode */}
              {addStatsStep === 3 && (
                <div>
                  <div style={{ display: 'flex', alignItems: 'center', gap: '16px', marginBottom: '24px', flexWrap: 'wrap' }}>
                    <button onClick={() => { setAddStatsStep(2); setAddStatsMode(''); setAddStatsImagePreview(null); setAddStatsExtractedData(null); }} style={{ background: 'rgba(255,255,255,0.1)', border: 'none', borderRadius: '10px', padding: '10px 16px', color: '#fff', fontSize: '14px', cursor: 'pointer' }}>← Retour</button>
                    <span style={{ background: addStatsCampagne === 'fa' ? 'rgba(255,152,0,0.2)' : addStatsCampagne === 'ifi' ? 'rgba(156,39,176,0.2)' : 'rgba(76,175,80,0.2)', color: addStatsCampagne === 'fa' ? '#ffb74d' : addStatsCampagne === 'ifi' ? '#ce93d8' : '#81c784', padding: '8px 16px', borderRadius: '20px', fontSize: '14px', fontWeight: '600' }}>
                      {addStatsCampagne === 'fa' ? '🎄 Fin d\'année' : addStatsCampagne === 'ifi' ? '💎 IFI' : '📅 Annuelle'}
                    </span>
                    <span style={{ background: 'rgba(0,217,255,0.2)', color: '#00d9ff', padding: '8px 16px', borderRadius: '20px', fontSize: '14px', fontWeight: '600' }}>
                      {addStatsPeriode === '2025' ? '📈 2025' : addStatsPeriode === '2024' ? '📊 2024' : addStatsPeriode === '2023' ? '📁 2023' : '📂 2022'}
                    </span>
                  </div>

                  {/* Checkboxes années supplémentaires */}
                  <div style={{ background: 'rgba(255,255,255,0.03)', borderRadius: '12px', padding: '20px', marginBottom: '24px', border: '1px solid rgba(255,255,255,0.1)' }}>
                    <p style={{ color: 'rgba(255,255,255,0.7)', fontSize: '14px', marginBottom: '16px', fontWeight: '600' }}>📌 Ajouter d'autres années ? (optionnel)</p>
                    <div style={{ display: 'flex', gap: '16px', flexWrap: 'wrap' }}>
                      {addStatsPeriode !== '2024' && (
                        <label style={{ display: 'flex', alignItems: 'center', gap: '8px', cursor: 'pointer', color: '#fff' }}>
                          <input type="checkbox" checked={addStatsExtraYears.includes('2024')} onChange={(e) => setAddStatsExtraYears(e.target.checked ? [...addStatsExtraYears, '2024'] : addStatsExtraYears.filter(y => y !== '2024'))} style={{ width: '18px', height: '18px', accentColor: '#4caf50' }} />
                          <span>2024</span>
                        </label>
                      )}
                      {addStatsPeriode !== '2023' && (
                        <label style={{ display: 'flex', alignItems: 'center', gap: '8px', cursor: 'pointer', color: '#fff' }}>
                          <input type="checkbox" checked={addStatsExtraYears.includes('2023')} onChange={(e) => setAddStatsExtraYears(e.target.checked ? [...addStatsExtraYears, '2023'] : addStatsExtraYears.filter(y => y !== '2023'))} style={{ width: '18px', height: '18px', accentColor: '#4caf50' }} />
                          <span>2023</span>
                        </label>
                      )}
                      {addStatsPeriode !== '2022' && (
                        <label style={{ display: 'flex', alignItems: 'center', gap: '8px', cursor: 'pointer', color: '#fff' }}>
                          <input type="checkbox" checked={addStatsExtraYears.includes('2022')} onChange={(e) => setAddStatsExtraYears(e.target.checked ? [...addStatsExtraYears, '2022'] : addStatsExtraYears.filter(y => y !== '2022'))} style={{ width: '18px', height: '18px', accentColor: '#4caf50' }} />
                          <span>2022</span>
                        </label>
                      )}
                      <label style={{ display: 'flex', alignItems: 'center', gap: '8px', cursor: 'pointer', color: '#fff' }}>
                        <input type="checkbox" checked={addStatsExtraYears.includes('2021')} onChange={(e) => setAddStatsExtraYears(e.target.checked ? [...addStatsExtraYears, '2021'] : addStatsExtraYears.filter(y => y !== '2021'))} style={{ width: '18px', height: '18px', accentColor: '#4caf50' }} />
                        <span>2021</span>
                      </label>
                      <label style={{ display: 'flex', alignItems: 'center', gap: '8px', cursor: 'pointer', color: '#fff' }}>
                        <input type="checkbox" checked={addStatsExtraYears.includes('2020')} onChange={(e) => setAddStatsExtraYears(e.target.checked ? [...addStatsExtraYears, '2020'] : addStatsExtraYears.filter(y => y !== '2020'))} style={{ width: '18px', height: '18px', accentColor: '#4caf50' }} />
                        <span>2020</span>
                      </label>
                    </div>
                  </div>

                  <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(300px, 1fr))', gap: '24px' }}>
                    {/* Option Excel */}
                    <div style={{ background: 'rgba(255,255,255,0.03)', borderRadius: '16px', padding: '32px', border: '2px dashed rgba(76,175,80,0.3)', textAlign: 'center' }}>
                      <div style={{ fontSize: '48px', marginBottom: '16px' }}>📊</div>
                      <h3 style={{ fontSize: '18px', marginBottom: '8px', color: '#fff' }}>Import Excel</h3>
                      <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '13px', marginBottom: '16px' }}>Importez un fichier Excel et l'IA extrait les données</p>
                      
                      <div style={{ background: 'rgba(76,175,80,0.1)', border: '1px solid rgba(76,175,80,0.2)', borderRadius: '8px', padding: '12px', marginBottom: '20px', textAlign: 'left' }}>
                        <p style={{ color: '#81c784', fontSize: '11px', fontWeight: '600', margin: '0 0 6px' }}>🤖 L'IA détecte automatiquement :</p>
                        <p style={{ color: 'rgba(255,255,255,0.6)', fontSize: '11px', margin: '0 0 4px' }}>• Les noms des associations</p>
                        <p style={{ color: 'rgba(255,255,255,0.6)', fontSize: '11px', margin: '0 0 4px' }}>• Les montants et nombres de dons</p>
                        <p style={{ color: 'rgba(255,255,255,0.6)', fontSize: '11px', margin: '0' }}>• Les années (2020-2025)</p>
                      </div>
                      
                      {!addStatsExcelFile ? (
                        <label style={{ display: 'inline-block', padding: '12px 24px', background: 'linear-gradient(135deg, #4caf50, #66bb6a)', borderRadius: '10px', color: '#fff', fontWeight: '600', cursor: 'pointer' }}>
                          Choisir un fichier Excel
                          <input type="file" accept=".xlsx,.xls,.csv" onChange={(e) => {
                            const file = e.target.files[0];
                            if (file) {
                              setAddStatsExcelFile(file);
                              analyzeExcelFile(file);
                            }
                          }} style={{ display: 'none' }} />
                        </label>
                      ) : (
                        <div style={{ display: 'flex', gap: '8px', justifyContent: 'center', flexDirection: 'column', alignItems: 'center' }}>
                          <p style={{ color: '#81c784', fontSize: '13px', marginBottom: '8px' }}>📄 {addStatsExcelFile.name}</p>
                          <button onClick={() => { setAddStatsExcelFile(null); setAddStatsError(''); }} style={{ padding: '8px 16px', background: 'rgba(255,255,255,0.1)', border: 'none', borderRadius: '6px', color: '#fff', cursor: 'pointer', fontSize: '12px' }}>Changer de fichier</button>
                          {addStatsExcelLoading && (
                            <div style={{ display: 'flex', alignItems: 'center', gap: '8px', color: '#81c784', fontSize: '13px' }}>
                              <div style={{ width: '16px', height: '16px', border: '2px solid #81c784', borderTopColor: 'transparent', borderRadius: '50%', animation: 'spin 1s linear infinite' }}></div>
                              Analyse IA en cours...
                            </div>
                          )}
                          {addStatsError && <p style={{ color: '#ff5252', fontSize: '12px', marginTop: '8px' }}>{addStatsError}</p>}
                        </div>
                      )}
                    </div>

                    {/* Option Manuelle */}
                    <div style={{ background: 'rgba(255,255,255,0.03)', borderRadius: '16px', padding: '32px', border: '1px solid rgba(255,255,255,0.1)', textAlign: 'center' }}>
                      <div style={{ fontSize: '48px', marginBottom: '16px' }}>✏️</div>
                      <h3 style={{ fontSize: '18px', marginBottom: '8px', color: '#fff' }}>Saisie manuelle</h3>
                      <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '13px', marginBottom: '20px' }}>Entrez les données directement</p>
                      <button 
                        onClick={() => { setAddStatsMode('manual'); setAddStatsMultiData([{ nom: '', secteur: CATEGORIES[0], clientId: '' }]); setAddStatsStep(4); }}
                        style={{ padding: '12px 24px', background: 'linear-gradient(135deg, #4caf50, #66bb6a)', border: 'none', borderRadius: '10px', color: '#fff', fontWeight: '600', cursor: 'pointer' }}
                      >
                        Saisir manuellement
                      </button>
                    </div>

                    {/* Option Image */}
                    <div style={{ background: 'rgba(255,255,255,0.03)', borderRadius: '16px', padding: '32px', border: '2px dashed rgba(0,217,255,0.3)', textAlign: 'center' }}>
                      <div style={{ fontSize: '48px', marginBottom: '16px' }}>📷</div>
                      <h3 style={{ fontSize: '18px', marginBottom: '8px', color: '#fff' }}>Import par image</h3>
                      <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '13px', marginBottom: '16px' }}>Uploadez une capture d'écran et l'IA extrait les données</p>
                      
                      <div style={{ background: 'rgba(255,193,7,0.1)', border: '1px solid rgba(255,193,7,0.2)', borderRadius: '8px', padding: '12px', marginBottom: '20px', textAlign: 'left' }}>
                        <p style={{ color: '#ffc107', fontSize: '11px', fontWeight: '600', margin: '0 0 6px' }}>📋 Données requises dans l'image :</p>
                        <p style={{ color: 'rgba(255,255,255,0.6)', fontSize: '11px', margin: '0 0 4px' }}>• Nom du client + Secteur</p>
                        <p style={{ color: 'rgba(255,255,255,0.6)', fontSize: '11px', margin: '0 0 8px' }}>• Collecte + Nombre de dons pour chaque année</p>
                        <a href="https://sallitucludo.github.io/testludo/image.png" target="_blank" rel="noopener noreferrer" style={{ color: '#00d9ff', fontSize: '11px', textDecoration: 'none' }}>👁️ Voir l'exemple d'image à insérer</a>
                      </div>
                      
                      {!addStatsImagePreview ? (
                        <label style={{ display: 'inline-block', padding: '12px 24px', background: 'linear-gradient(135deg, #00d9ff, #0099ff)', borderRadius: '10px', color: '#fff', fontWeight: '600', cursor: 'pointer' }}>
                          Choisir une image
                          <input type="file" accept="image/*" onChange={(e) => {
                            const file = e.target.files[0];
                            if (file) {
                              setAddStatsImage(file);
                              const reader = new FileReader();
                              reader.onloadend = () => setAddStatsImagePreview(reader.result);
                              reader.readAsDataURL(file);
                              setAddStatsMode('image');
                            }
                          }} style={{ display: 'none' }} />
                        </label>
                      ) : (
                        <>
                          <img src={addStatsImagePreview} alt="Preview" style={{ maxWidth: '100%', maxHeight: '120px', borderRadius: '8px', marginBottom: '12px' }} />
                          <div style={{ display: 'flex', gap: '8px', justifyContent: 'center', flexDirection: 'column', alignItems: 'center' }}>
                            <button onClick={() => { setAddStatsImage(null); setAddStatsImagePreview(null); setAddStatsMode(''); setAddStatsError(''); }} style={{ padding: '8px 16px', background: 'rgba(255,255,255,0.1)', border: 'none', borderRadius: '6px', color: '#fff', cursor: 'pointer', fontSize: '12px' }}>Changer d'image</button>
                            <button 
                              onClick={analyzeAddStatsImage} 
                              disabled={addStatsLoading}
                              style={{ padding: '12px 24px', background: 'linear-gradient(135deg, #00d9ff, #0099ff)', border: 'none', borderRadius: '10px', color: '#fff', fontWeight: '600', cursor: addStatsLoading ? 'wait' : 'pointer', fontSize: '14px', display: 'flex', alignItems: 'center', gap: '8px' }}
                            >
                              {addStatsLoading ? (
                                <><div style={{ width: '16px', height: '16px', border: '2px solid #fff', borderTopColor: 'transparent', borderRadius: '50%', animation: 'spin 1s linear infinite' }}></div> Analyse en cours...</>
                              ) : (
                                <>🤖 Analyser avec l'IA</>
                              )}
                            </button>
                            {addStatsError && <p style={{ color: '#ff5252', fontSize: '12px', marginTop: '8px' }}>{addStatsError}</p>}
                          </div>
                        </>
                      )}
                    </div>
                  </div>
                </div>
              )}
              {/* ÉTAPE 3 : Formulaire de saisie/vérification */}
              {addStatsStep === 4 && (
                <div style={{ maxWidth: addStatsMultiData.length > 1 ? '900px' : '600px', margin: '0 auto' }}>
                  <div style={{ display: 'flex', alignItems: 'center', gap: '16px', marginBottom: '24px', flexWrap: 'wrap' }}>
                    <button onClick={() => { setAddStatsStep(3); }} style={{ background: 'rgba(255,255,255,0.1)', border: 'none', borderRadius: '10px', padding: '10px 16px', color: '#fff', fontSize: '14px', cursor: 'pointer' }}>← Retour</button>
                    <span style={{ background: addStatsCampagne === 'fa' ? 'rgba(255,152,0,0.2)' : addStatsCampagne === 'ifi' ? 'rgba(156,39,176,0.2)' : 'rgba(76,175,80,0.2)', color: addStatsCampagne === 'fa' ? '#ffb74d' : addStatsCampagne === 'ifi' ? '#ce93d8' : '#81c784', padding: '8px 16px', borderRadius: '20px', fontSize: '14px', fontWeight: '600' }}>
                      {addStatsCampagne === 'fa' ? '🎄 Fin d\'année' : addStatsCampagne === 'ifi' ? '💎 IFI' : '📅 Annuelle'}
                    </span>
                    <span style={{ background: 'rgba(0,217,255,0.2)', color: '#00d9ff', padding: '8px 16px', borderRadius: '20px', fontSize: '14px', fontWeight: '600' }}>
                      {addStatsPeriode === '2025' ? '📈 2025' : addStatsPeriode === '2024' ? '📊 2024' : addStatsPeriode === '2023' ? '📁 2023' : '📂 2022'}
                    </span>
                    {addStatsExtraYears.length > 0 && <span style={{ background: 'rgba(76,175,80,0.2)', color: '#81c784', padding: '6px 12px', borderRadius: '12px', fontSize: '12px' }}>+ {addStatsExtraYears.join(', ')}</span>}
                    {addStatsMode === 'image' && addStatsMultiData.length > 0 && <span style={{ background: 'rgba(0,217,255,0.2)', color: '#00d9ff', padding: '6px 12px', borderRadius: '12px', fontSize: '12px' }}>📷 {addStatsMultiData.length} client{addStatsMultiData.length > 1 ? 's' : ''} extrait{addStatsMultiData.length > 1 ? 's' : ''}</span>}
                    {addStatsMode === 'excel' && addStatsMultiData.length > 0 && <span style={{ background: 'rgba(76,175,80,0.2)', color: '#81c784', padding: '6px 12px', borderRadius: '12px', fontSize: '12px' }}>📊 {addStatsMultiData.length} client{addStatsMultiData.length > 1 ? 's' : ''} importé{addStatsMultiData.length > 1 ? 's' : ''}</span>}
                  </div>

                  {/* SI 0 CLIENTS - Afficher formulaire vide */}
                  {addStatsMultiData.length === 0 && (
                    <div style={{ background: 'rgba(255,255,255,0.03)', borderRadius: '20px', padding: '32px', border: '1px solid rgba(255,255,255,0.06)' }}>
                      {addStatsMode === 'image' && (
                        <div style={{ background: 'rgba(255,152,0,0.1)', borderRadius: '12px', padding: '16px', marginBottom: '24px', border: '1px solid rgba(255,152,0,0.3)', display: 'flex', alignItems: 'center', gap: '12px' }}>
                          <span style={{ fontSize: '24px' }}>⚠️</span>
                          <div>
                            <p style={{ color: '#ffb74d', fontSize: '14px', fontWeight: '600', margin: '0 0 4px' }}>Aucun client détecté automatiquement</p>
                            <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '12px', margin: 0 }}>Vous pouvez saisir les données manuellement ci-dessous</p>
                          </div>
                        </div>
                      )}
                      <h2 style={{ fontSize: '22px', marginBottom: '8px', color: '#fff' }}>Saisir les données</h2>
                      <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '14px', marginBottom: '28px' }}>
                        Campagne {addStatsCampagne === 'fa' ? 'FA' : addStatsCampagne === 'ifi' ? 'IFI' : 'Annuelle'} - {addStatsPeriode}
                      </p>
                      <button 
                        onClick={() => setAddStatsMultiData([{ nom: '', secteur: CATEGORIES[0], clientId: '' }])}
                        style={{ padding: '14px 28px', background: 'linear-gradient(135deg, #4caf50, #66bb6a)', border: 'none', borderRadius: '12px', color: '#fff', fontWeight: '600', cursor: 'pointer', fontSize: '15px' }}
                      >
                        ➕ Ajouter un client manuellement
                      </button>
                    </div>
                  )}

                  {/* MODE SINGLE (1 seul client) */}
                  {addStatsMultiData.length === 1 && (
                    <div style={{ background: 'rgba(255,255,255,0.03)', borderRadius: '20px', padding: '32px', border: '1px solid rgba(255,255,255,0.06)' }}>
                      <h2 style={{ fontSize: '22px', marginBottom: '8px', color: '#fff' }}>{addStatsMode === 'image' ? 'Vérifiez les données extraites' : 'Saisir les données'}</h2>
                      <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '14px', marginBottom: '28px' }}>
                        Campagne {addStatsCampagne === 'fa' ? 'FA' : addStatsCampagne === 'ifi' ? 'IFI' : 'Annuelle'} - {addStatsPeriode === '2025vs2024' ? '2025 vs 2024' : addStatsPeriode}
                        {addStatsExtraYears.length > 0 && ` + ${addStatsExtraYears.join(', ')}`}
                      </p>

                      {/* Sélection du client */}
                      <div style={{ marginBottom: '24px' }}>
                        <label style={{ display: 'block', color: 'rgba(255,255,255,0.7)', fontSize: '13px', marginBottom: '8px', fontWeight: '500' }}>Client *</label>
                        <select 
                          value={addStatsMultiData[0]?.clientId || ''} 
                          onChange={(e) => {
                            const selectedId = e.target.value;
                            if (selectedId === '__new__') {
                              setAddStatsMultiData([{...addStatsMultiData[0], clientId: '__new__', nom: '', secteur: CATEGORIES[0], isNewClient: true}]);
                            } else if (selectedId) {
                              const client = firebaseAssociations.find(a => a.id === selectedId);
                              setAddStatsMultiData([{...addStatsMultiData[0], clientId: selectedId, nom: client?.nom || '', secteur: client?.secteur || CATEGORIES[0], isNewClient: false}]);
                            } else {
                              setAddStatsMultiData([{...addStatsMultiData[0], clientId: '', nom: '', secteur: CATEGORIES[0], isNewClient: false}]);
                            }
                          }} 
                          style={{ width: '100%', padding: '14px 16px', background: 'rgba(255,255,255,0.05)', border: '1px solid rgba(255,255,255,0.1)', borderRadius: '10px', color: '#fff', fontSize: '15px', cursor: 'pointer' }}
                        >
                          <option value="">-- Sélectionner un client --</option>
                          {firebaseAssociations.map(a => <option key={a.id} value={a.id}>{a.nom} ({a.secteur})</option>)}
                          <option value="__new__">➕ Ajouter un nouveau client...</option>
                        </select>
                      </div>

                      {/* Affichage si client existant sélectionné */}
                      {addStatsMultiData[0]?.clientId && addStatsMultiData[0]?.clientId !== '__new__' && (
                        <div style={{ background: 'rgba(0,217,255,0.05)', borderRadius: '12px', padding: '16px', marginBottom: '24px', border: '1px solid rgba(0,217,255,0.2)', display: 'flex', alignItems: 'center', gap: '12px' }}>
                          <span style={{ fontSize: '24px' }}>🏢</span>
                          <div>
                            <p style={{ color: '#00d9ff', fontSize: '16px', fontWeight: '600', margin: '0 0 4px' }}>{addStatsMultiData[0]?.nom}</p>
                            <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '13px', margin: 0 }}>{addStatsMultiData[0]?.secteur}</p>
                          </div>
                        </div>
                      )}

                      {/* Formulaire nouveau client */}
                      {addStatsMultiData[0]?.clientId === '__new__' && (
                        <div style={{ background: 'linear-gradient(135deg, rgba(255,193,7,0.1) 0%, rgba(255,152,0,0.05) 100%)', borderRadius: '16px', padding: '24px', marginBottom: '24px', border: '2px solid rgba(255,193,7,0.3)' }}>
                          <div style={{ display: 'flex', alignItems: 'center', gap: '12px', marginBottom: '20px' }}>
                            <span style={{ fontSize: '28px' }}>🆕</span>
                            <div>
                              <h4 style={{ color: '#ffc107', fontSize: '16px', fontWeight: '700', margin: '0 0 4px' }}>Nouveau client détecté</h4>
                              <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '13px', margin: 0 }}>Ce client sera ajouté à la base de données</p>
                            </div>
                          </div>
                          
                          <div style={{ marginBottom: '16px' }}>
                            <label style={{ display: 'block', color: 'rgba(255,255,255,0.7)', fontSize: '13px', marginBottom: '8px', fontWeight: '500' }}>Nom du nouveau client *</label>
                            <input 
                              type="text" 
                              value={addStatsMultiData[0]?.nom || ''} 
                              onChange={(e) => setAddStatsMultiData([{...addStatsMultiData[0], nom: e.target.value}])} 
                              placeholder="Ex: Fondation de France" 
                              style={{ width: '100%', padding: '14px 16px', background: 'rgba(0,0,0,0.2)', border: '2px solid rgba(255,193,7,0.3)', borderRadius: '10px', color: '#fff', fontSize: '15px', outline: 'none' }} 
                            />
                          </div>

                          <div>
                            <label style={{ display: 'block', color: 'rgba(255,255,255,0.7)', fontSize: '13px', marginBottom: '8px', fontWeight: '500' }}>Secteur *</label>
                            <select 
                              value={addStatsMultiData[0]?.secteur || CATEGORIES[0]} 
                              onChange={(e) => setAddStatsMultiData([{...addStatsMultiData[0], secteur: e.target.value}])} 
                              style={{ width: '100%', padding: '14px 16px', background: 'rgba(0,0,0,0.2)', border: '2px solid rgba(255,193,7,0.3)', borderRadius: '10px', color: '#fff', fontSize: '15px', cursor: 'pointer' }}
                            >
                              {CATEGORIES.map(cat => <option key={cat} value={cat}>{cat}</option>)}
                            </select>
                          </div>
                          
                          <div style={{ marginTop: '16px', padding: '12px', background: 'rgba(255,193,7,0.1)', borderRadius: '8px', display: 'flex', alignItems: 'center', gap: '10px' }}>
                            <span style={{ fontSize: '16px' }}>⚠️</span>
                            <p style={{ color: 'rgba(255,255,255,0.7)', fontSize: '12px', margin: 0 }}>
                              Vérifiez bien que ce client n'existe pas déjà dans la liste avant de l'ajouter.
                            </p>
                          </div>
                        </div>
                      )}

                      {/* Champs dynamiques selon la période */}
                      
                      {/* Période 2025 */}
                      {addStatsPeriode === '2025' && (
                        <>
                          <div style={{ background: 'rgba(76,175,80,0.05)', borderRadius: '12px', padding: '20px', marginBottom: '16px', border: '1px solid rgba(76,175,80,0.15)' }}>
                            <p style={{ color: '#4caf50', fontSize: '12px', fontWeight: '600', marginBottom: '16px', textTransform: 'uppercase' }}>📈 Données 2025</p>
                            <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '16px' }}>
                              <div>
                                <label style={{ display: 'block', color: 'rgba(255,255,255,0.5)', fontSize: '12px', marginBottom: '6px' }}>Collecte *</label>
                                <input type="text" inputMode="numeric" pattern="[0-9]*" onKeyDown={onlyNumbers} value={addStatsMultiData[0]?.collecte2025 ? formatNumber(addStatsMultiData[0].collecte2025) + ' €' : ''} onChange={(e) => setAddStatsMultiData([{...addStatsMultiData[0], collecte2025: e.target.value.replace(/[^\d]/g, '')}])} placeholder="550 000 €" style={{ width: '100%', padding: '12px 14px', background: 'rgba(0,0,0,0.2)', border: '1px solid rgba(76,175,80,0.2)', borderRadius: '8px', color: '#fff', fontSize: '14px', outline: 'none' }} />
                              </div>
                              <div>
                                <label style={{ display: 'block', color: 'rgba(255,255,255,0.5)', fontSize: '12px', marginBottom: '6px' }}>Nombre de dons</label>
                                <input type="text" inputMode="numeric" pattern="[0-9]*" onKeyDown={onlyNumbers} value={addStatsMultiData[0]?.dons2025 ? formatNumber(addStatsMultiData[0].dons2025) : ''} onChange={(e) => setAddStatsMultiData([{...addStatsMultiData[0], dons2025: e.target.value.replace(/[^\d]/g, '')}])} placeholder="2 800" style={{ width: '100%', padding: '12px 14px', background: 'rgba(0,0,0,0.2)', border: '1px solid rgba(76,175,80,0.2)', borderRadius: '8px', color: '#fff', fontSize: '14px', outline: 'none' }} />
                              </div>
                            </div>
                          </div>
                          {addStatsExtraYears.includes('2024') && (
                            <div style={{ background: 'rgba(0,217,255,0.05)', borderRadius: '12px', padding: '20px', marginBottom: '16px', border: '1px solid rgba(0,217,255,0.15)' }}>
                              <p style={{ color: '#00d9ff', fontSize: '12px', fontWeight: '600', marginBottom: '16px', textTransform: 'uppercase' }}>📊 Données 2024</p>
                              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '16px' }}>
                                <div><label style={{ display: 'block', color: 'rgba(255,255,255,0.5)', fontSize: '12px', marginBottom: '6px' }}>Collecte</label><input type="text" inputMode="numeric" pattern="[0-9]*" onKeyDown={onlyNumbers} value={addStatsMultiData[0]?.collecte2024 ? formatNumber(addStatsMultiData[0].collecte2024) + ' €' : ''} onChange={(e) => setAddStatsMultiData([{...addStatsMultiData[0], collecte2024: e.target.value.replace(/[^\d]/g, '')}])} placeholder="500 000 €" style={{ width: '100%', padding: '12px 14px', background: 'rgba(0,0,0,0.2)', border: '1px solid rgba(0,217,255,0.2)', borderRadius: '8px', color: '#fff', fontSize: '14px' }} /></div>
                                <div><label style={{ display: 'block', color: 'rgba(255,255,255,0.5)', fontSize: '12px', marginBottom: '6px' }}>Nombre de dons</label><input type="text" inputMode="numeric" pattern="[0-9]*" onKeyDown={onlyNumbers} value={addStatsMultiData[0]?.dons2024 ? formatNumber(addStatsMultiData[0].dons2024) : ''} onChange={(e) => setAddStatsMultiData([{...addStatsMultiData[0], dons2024: e.target.value.replace(/[^\d]/g, '')}])} placeholder="2 500" style={{ width: '100%', padding: '12px 14px', background: 'rgba(0,0,0,0.2)', border: '1px solid rgba(0,217,255,0.2)', borderRadius: '8px', color: '#fff', fontSize: '14px' }} /></div>
                              </div>
                            </div>
                          )}
                          {addStatsExtraYears.includes('2023') && (
                            <div style={{ background: 'rgba(255,193,7,0.05)', borderRadius: '12px', padding: '20px', marginBottom: '16px', border: '1px solid rgba(255,193,7,0.15)' }}>
                              <p style={{ color: '#ffc107', fontSize: '12px', fontWeight: '600', marginBottom: '16px', textTransform: 'uppercase' }}>📁 Données 2023</p>
                              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '16px' }}>
                                <div><label style={{ display: 'block', color: 'rgba(255,255,255,0.5)', fontSize: '12px', marginBottom: '6px' }}>Collecte</label><input type="text" inputMode="numeric" pattern="[0-9]*" onKeyDown={onlyNumbers} value={addStatsMultiData[0]?.collecte2023 ? formatNumber(addStatsMultiData[0].collecte2023) + ' €' : ''} onChange={(e) => setAddStatsMultiData([{...addStatsMultiData[0], collecte2023: e.target.value.replace(/[^\d]/g, '')}])} placeholder="480 000 €" style={{ width: '100%', padding: '12px 14px', background: 'rgba(0,0,0,0.2)', border: '1px solid rgba(255,193,7,0.2)', borderRadius: '8px', color: '#fff', fontSize: '14px' }} /></div>
                                <div><label style={{ display: 'block', color: 'rgba(255,255,255,0.5)', fontSize: '12px', marginBottom: '6px' }}>Nombre de dons</label><input type="text" inputMode="numeric" pattern="[0-9]*" onKeyDown={onlyNumbers} value={addStatsMultiData[0]?.dons2023 ? formatNumber(addStatsMultiData[0].dons2023) : ''} onChange={(e) => setAddStatsMultiData([{...addStatsMultiData[0], dons2023: e.target.value.replace(/[^\d]/g, '')}])} placeholder="2 300" style={{ width: '100%', padding: '12px 14px', background: 'rgba(0,0,0,0.2)', border: '1px solid rgba(255,193,7,0.2)', borderRadius: '8px', color: '#fff', fontSize: '14px' }} /></div>
                              </div>
                            </div>
                          )}
                          {addStatsExtraYears.includes('2022') && (
                            <div style={{ background: 'rgba(156,39,176,0.05)', borderRadius: '12px', padding: '20px', marginBottom: '16px', border: '1px solid rgba(156,39,176,0.15)' }}>
                              <p style={{ color: '#ce93d8', fontSize: '12px', fontWeight: '600', marginBottom: '16px', textTransform: 'uppercase' }}>📂 Données 2022</p>
                              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '16px' }}>
                                <div><label style={{ display: 'block', color: 'rgba(255,255,255,0.5)', fontSize: '12px', marginBottom: '6px' }}>Collecte</label><input type="text" inputMode="numeric" pattern="[0-9]*" onKeyDown={onlyNumbers} value={addStatsMultiData[0]?.collecte2022 ? formatNumber(addStatsMultiData[0].collecte2022) + ' €' : ''} onChange={(e) => setAddStatsMultiData([{...addStatsMultiData[0], collecte2022: e.target.value.replace(/[^\d]/g, '')}])} placeholder="450 000 €" style={{ width: '100%', padding: '12px 14px', background: 'rgba(0,0,0,0.2)', border: '1px solid rgba(156,39,176,0.2)', borderRadius: '8px', color: '#fff', fontSize: '14px' }} /></div>
                                <div><label style={{ display: 'block', color: 'rgba(255,255,255,0.5)', fontSize: '12px', marginBottom: '6px' }}>Nombre de dons</label><input type="text" inputMode="numeric" pattern="[0-9]*" onKeyDown={onlyNumbers} value={addStatsMultiData[0]?.dons2022 ? formatNumber(addStatsMultiData[0].dons2022) : ''} onChange={(e) => setAddStatsMultiData([{...addStatsMultiData[0], dons2022: e.target.value.replace(/[^\d]/g, '')}])} placeholder="2 200" style={{ width: '100%', padding: '12px 14px', background: 'rgba(0,0,0,0.2)', border: '1px solid rgba(156,39,176,0.2)', borderRadius: '8px', color: '#fff', fontSize: '14px' }} /></div>
                              </div>
                            </div>
                          )}
                          {addStatsExtraYears.includes('2021') && (
                            <div style={{ background: 'rgba(0,217,255,0.05)', borderRadius: '12px', padding: '20px', marginBottom: '16px', border: '1px solid rgba(0,217,255,0.15)' }}>
                              <p style={{ color: '#00d9ff', fontSize: '12px', fontWeight: '600', marginBottom: '16px', textTransform: 'uppercase' }}>📂 Données 2021</p>
                              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '16px' }}>
                                <div><label style={{ display: 'block', color: 'rgba(255,255,255,0.5)', fontSize: '12px', marginBottom: '6px' }}>Collecte</label><input type="text" inputMode="numeric" pattern="[0-9]*" onKeyDown={onlyNumbers} value={addStatsMultiData[0]?.collecte2021 ? formatNumber(addStatsMultiData[0].collecte2021) + ' €' : ''} onChange={(e) => setAddStatsMultiData([{...addStatsMultiData[0], collecte2021: e.target.value.replace(/[^\d]/g, '')}])} placeholder="420 000 €" style={{ width: '100%', padding: '12px 14px', background: 'rgba(0,0,0,0.2)', border: '1px solid rgba(0,217,255,0.2)', borderRadius: '8px', color: '#fff', fontSize: '14px' }} /></div>
                                <div><label style={{ display: 'block', color: 'rgba(255,255,255,0.5)', fontSize: '12px', marginBottom: '6px' }}>Nombre de dons</label><input type="text" inputMode="numeric" pattern="[0-9]*" onKeyDown={onlyNumbers} value={addStatsMultiData[0]?.dons2021 ? formatNumber(addStatsMultiData[0].dons2021) : ''} onChange={(e) => setAddStatsMultiData([{...addStatsMultiData[0], dons2021: e.target.value.replace(/[^\d]/g, '')}])} placeholder="2 100" style={{ width: '100%', padding: '12px 14px', background: 'rgba(0,0,0,0.2)', border: '1px solid rgba(0,217,255,0.2)', borderRadius: '8px', color: '#fff', fontSize: '14px' }} /></div>
                              </div>
                            </div>
                          )}
                          {addStatsExtraYears.includes('2020') && (
                            <div style={{ background: 'rgba(255,82,82,0.05)', borderRadius: '12px', padding: '20px', marginBottom: '16px', border: '1px solid rgba(255,82,82,0.15)' }}>
                              <p style={{ color: '#ff5252', fontSize: '12px', fontWeight: '600', marginBottom: '16px', textTransform: 'uppercase' }}>📂 Données 2020</p>
                              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '16px' }}>
                                <div><label style={{ display: 'block', color: 'rgba(255,255,255,0.5)', fontSize: '12px', marginBottom: '6px' }}>Collecte</label><input type="text" inputMode="numeric" pattern="[0-9]*" onKeyDown={onlyNumbers} value={addStatsMultiData[0]?.collecte2020 ? formatNumber(addStatsMultiData[0].collecte2020) + ' €' : ''} onChange={(e) => setAddStatsMultiData([{...addStatsMultiData[0], collecte2020: e.target.value.replace(/[^\d]/g, '')}])} placeholder="400 000 €" style={{ width: '100%', padding: '12px 14px', background: 'rgba(0,0,0,0.2)', border: '1px solid rgba(255,82,82,0.2)', borderRadius: '8px', color: '#fff', fontSize: '14px' }} /></div>
                                <div><label style={{ display: 'block', color: 'rgba(255,255,255,0.5)', fontSize: '12px', marginBottom: '6px' }}>Nombre de dons</label><input type="text" inputMode="numeric" pattern="[0-9]*" onKeyDown={onlyNumbers} value={addStatsMultiData[0]?.dons2020 ? formatNumber(addStatsMultiData[0].dons2020) : ''} onChange={(e) => setAddStatsMultiData([{...addStatsMultiData[0], dons2020: e.target.value.replace(/[^\d]/g, '')}])} placeholder="2 000" style={{ width: '100%', padding: '12px 14px', background: 'rgba(0,0,0,0.2)', border: '1px solid rgba(255,82,82,0.2)', borderRadius: '8px', color: '#fff', fontSize: '14px' }} /></div>
                              </div>
                            </div>
                          )}
                        </>
                      )}

                      {/* Période 2024 */}
                      {addStatsPeriode === '2024' && (
                        <>
                          <div style={{ background: 'rgba(0,217,255,0.05)', borderRadius: '12px', padding: '20px', marginBottom: '16px', border: '1px solid rgba(0,217,255,0.15)' }}>
                            <p style={{ color: '#00d9ff', fontSize: '12px', fontWeight: '600', marginBottom: '16px', textTransform: 'uppercase' }}>📊 Données 2024</p>
                            <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '16px' }}>
                              <div>
                                <label style={{ display: 'block', color: 'rgba(255,255,255,0.5)', fontSize: '12px', marginBottom: '6px' }}>Collecte *</label>
                                <input type="text" inputMode="numeric" pattern="[0-9]*" onKeyDown={onlyNumbers} value={addStatsMultiData[0]?.collecte2024 ? formatNumber(addStatsMultiData[0].collecte2024) + ' €' : ''} onChange={(e) => setAddStatsMultiData([{...addStatsMultiData[0], collecte2024: e.target.value.replace(/[^\d]/g, '')}])} placeholder="500 000 €" style={{ width: '100%', padding: '12px 14px', background: 'rgba(0,0,0,0.2)', border: '1px solid rgba(0,217,255,0.2)', borderRadius: '8px', color: '#fff', fontSize: '14px', outline: 'none' }} />
                              </div>
                              <div>
                                <label style={{ display: 'block', color: 'rgba(255,255,255,0.5)', fontSize: '12px', marginBottom: '6px' }}>Nombre de dons</label>
                                <input type="text" inputMode="numeric" pattern="[0-9]*" onKeyDown={onlyNumbers} value={addStatsMultiData[0]?.dons2024 ? formatNumber(addStatsMultiData[0].dons2024) : ''} onChange={(e) => setAddStatsMultiData([{...addStatsMultiData[0], dons2024: e.target.value.replace(/[^\d]/g, '')}])} placeholder="2 500" style={{ width: '100%', padding: '12px 14px', background: 'rgba(0,0,0,0.2)', border: '1px solid rgba(0,217,255,0.2)', borderRadius: '8px', color: '#fff', fontSize: '14px', outline: 'none' }} />
                              </div>
                            </div>
                          </div>
                          {addStatsExtraYears.includes('2023') && (
                            <div style={{ background: 'rgba(255,193,7,0.05)', borderRadius: '12px', padding: '20px', marginBottom: '16px', border: '1px solid rgba(255,193,7,0.15)' }}>
                              <p style={{ color: '#ffc107', fontSize: '12px', fontWeight: '600', marginBottom: '16px', textTransform: 'uppercase' }}>📁 Données 2023</p>
                              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '16px' }}>
                                <div><label style={{ display: 'block', color: 'rgba(255,255,255,0.5)', fontSize: '12px', marginBottom: '6px' }}>Collecte</label><input type="text" inputMode="numeric" pattern="[0-9]*" onKeyDown={onlyNumbers} value={addStatsMultiData[0]?.collecte2023 ? formatNumber(addStatsMultiData[0].collecte2023) + ' €' : ''} onChange={(e) => setAddStatsMultiData([{...addStatsMultiData[0], collecte2023: e.target.value.replace(/[^\d]/g, '')}])} placeholder="480 000 €" style={{ width: '100%', padding: '12px 14px', background: 'rgba(0,0,0,0.2)', border: '1px solid rgba(255,193,7,0.2)', borderRadius: '8px', color: '#fff', fontSize: '14px' }} /></div>
                                <div><label style={{ display: 'block', color: 'rgba(255,255,255,0.5)', fontSize: '12px', marginBottom: '6px' }}>Nombre de dons</label><input type="text" inputMode="numeric" pattern="[0-9]*" onKeyDown={onlyNumbers} value={addStatsMultiData[0]?.dons2023 ? formatNumber(addStatsMultiData[0].dons2023) : ''} onChange={(e) => setAddStatsMultiData([{...addStatsMultiData[0], dons2023: e.target.value.replace(/[^\d]/g, '')}])} placeholder="2 400" style={{ width: '100%', padding: '12px 14px', background: 'rgba(0,0,0,0.2)', border: '1px solid rgba(255,193,7,0.2)', borderRadius: '8px', color: '#fff', fontSize: '14px' }} /></div>
                              </div>
                            </div>
                          )}
                          {addStatsExtraYears.includes('2022') && (
                            <div style={{ background: 'rgba(156,39,176,0.05)', borderRadius: '12px', padding: '20px', marginBottom: '16px', border: '1px solid rgba(156,39,176,0.15)' }}>
                              <p style={{ color: '#ce93d8', fontSize: '12px', fontWeight: '600', marginBottom: '16px', textTransform: 'uppercase' }}>📂 Données 2022</p>
                              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '16px' }}>
                                <div><label style={{ display: 'block', color: 'rgba(255,255,255,0.5)', fontSize: '12px', marginBottom: '6px' }}>Collecte</label><input type="text" inputMode="numeric" pattern="[0-9]*" onKeyDown={onlyNumbers} value={addStatsMultiData[0]?.collecte2022 ? formatNumber(addStatsMultiData[0].collecte2022) + ' €' : ''} onChange={(e) => setAddStatsMultiData([{...addStatsMultiData[0], collecte2022: e.target.value.replace(/[^\d]/g, '')}])} placeholder="450 000 €" style={{ width: '100%', padding: '12px 14px', background: 'rgba(0,0,0,0.2)', border: '1px solid rgba(156,39,176,0.2)', borderRadius: '8px', color: '#fff', fontSize: '14px' }} /></div>
                                <div><label style={{ display: 'block', color: 'rgba(255,255,255,0.5)', fontSize: '12px', marginBottom: '6px' }}>Nombre de dons</label><input type="text" inputMode="numeric" pattern="[0-9]*" onKeyDown={onlyNumbers} value={addStatsMultiData[0]?.dons2022 ? formatNumber(addStatsMultiData[0].dons2022) : ''} onChange={(e) => setAddStatsMultiData([{...addStatsMultiData[0], dons2022: e.target.value.replace(/[^\d]/g, '')}])} placeholder="2 200" style={{ width: '100%', padding: '12px 14px', background: 'rgba(0,0,0,0.2)', border: '1px solid rgba(156,39,176,0.2)', borderRadius: '8px', color: '#fff', fontSize: '14px' }} /></div>
                              </div>
                            </div>
                          )}
                          {addStatsExtraYears.includes('2021') && (
                            <div style={{ background: 'rgba(0,217,255,0.05)', borderRadius: '12px', padding: '20px', marginBottom: '16px', border: '1px solid rgba(0,217,255,0.15)' }}>
                              <p style={{ color: '#00d9ff', fontSize: '12px', fontWeight: '600', marginBottom: '16px', textTransform: 'uppercase' }}>📂 Données 2021</p>
                              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '16px' }}>
                                <div><label style={{ display: 'block', color: 'rgba(255,255,255,0.5)', fontSize: '12px', marginBottom: '6px' }}>Collecte</label><input type="text" inputMode="numeric" pattern="[0-9]*" onKeyDown={onlyNumbers} value={addStatsMultiData[0]?.collecte2021 ? formatNumber(addStatsMultiData[0].collecte2021) + ' €' : ''} onChange={(e) => setAddStatsMultiData([{...addStatsMultiData[0], collecte2021: e.target.value.replace(/[^\d]/g, '')}])} placeholder="420 000 €" style={{ width: '100%', padding: '12px 14px', background: 'rgba(0,0,0,0.2)', border: '1px solid rgba(0,217,255,0.2)', borderRadius: '8px', color: '#fff', fontSize: '14px' }} /></div>
                                <div><label style={{ display: 'block', color: 'rgba(255,255,255,0.5)', fontSize: '12px', marginBottom: '6px' }}>Nombre de dons</label><input type="text" inputMode="numeric" pattern="[0-9]*" onKeyDown={onlyNumbers} value={addStatsMultiData[0]?.dons2021 ? formatNumber(addStatsMultiData[0].dons2021) : ''} onChange={(e) => setAddStatsMultiData([{...addStatsMultiData[0], dons2021: e.target.value.replace(/[^\d]/g, '')}])} placeholder="2 100" style={{ width: '100%', padding: '12px 14px', background: 'rgba(0,0,0,0.2)', border: '1px solid rgba(0,217,255,0.2)', borderRadius: '8px', color: '#fff', fontSize: '14px' }} /></div>
                              </div>
                            </div>
                          )}
                          {addStatsExtraYears.includes('2020') && (
                            <div style={{ background: 'rgba(255,82,82,0.05)', borderRadius: '12px', padding: '20px', marginBottom: '16px', border: '1px solid rgba(255,82,82,0.15)' }}>
                              <p style={{ color: '#ff5252', fontSize: '12px', fontWeight: '600', marginBottom: '16px', textTransform: 'uppercase' }}>📂 Données 2020</p>
                              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '16px' }}>
                                <div><label style={{ display: 'block', color: 'rgba(255,255,255,0.5)', fontSize: '12px', marginBottom: '6px' }}>Collecte</label><input type="text" inputMode="numeric" pattern="[0-9]*" onKeyDown={onlyNumbers} value={addStatsMultiData[0]?.collecte2020 ? formatNumber(addStatsMultiData[0].collecte2020) + ' €' : ''} onChange={(e) => setAddStatsMultiData([{...addStatsMultiData[0], collecte2020: e.target.value.replace(/[^\d]/g, '')}])} placeholder="400 000 €" style={{ width: '100%', padding: '12px 14px', background: 'rgba(0,0,0,0.2)', border: '1px solid rgba(255,82,82,0.2)', borderRadius: '8px', color: '#fff', fontSize: '14px' }} /></div>
                                <div><label style={{ display: 'block', color: 'rgba(255,255,255,0.5)', fontSize: '12px', marginBottom: '6px' }}>Nombre de dons</label><input type="text" inputMode="numeric" pattern="[0-9]*" onKeyDown={onlyNumbers} value={addStatsMultiData[0]?.dons2020 ? formatNumber(addStatsMultiData[0].dons2020) : ''} onChange={(e) => setAddStatsMultiData([{...addStatsMultiData[0], dons2020: e.target.value.replace(/[^\d]/g, '')}])} placeholder="2 000" style={{ width: '100%', padding: '12px 14px', background: 'rgba(0,0,0,0.2)', border: '1px solid rgba(255,82,82,0.2)', borderRadius: '8px', color: '#fff', fontSize: '14px' }} /></div>
                              </div>
                            </div>
                          )}
                        </>
                      )}

                      {/* Période 2023 */}
                      {addStatsPeriode === '2023' && (
                        <>
                          <div style={{ background: 'rgba(255,193,7,0.05)', borderRadius: '12px', padding: '20px', marginBottom: '16px', border: '1px solid rgba(255,193,7,0.15)' }}>
                            <p style={{ color: '#ffc107', fontSize: '12px', fontWeight: '600', marginBottom: '16px', textTransform: 'uppercase' }}>📁 Données 2023</p>
                            <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '16px' }}>
                              <div>
                                <label style={{ display: 'block', color: 'rgba(255,255,255,0.5)', fontSize: '12px', marginBottom: '6px' }}>Collecte *</label>
                                <input type="text" inputMode="numeric" pattern="[0-9]*" onKeyDown={onlyNumbers} value={addStatsMultiData[0]?.collecte2023 ? formatNumber(addStatsMultiData[0].collecte2023) + ' €' : ''} onChange={(e) => setAddStatsMultiData([{...addStatsMultiData[0], collecte2023: e.target.value.replace(/[^\d]/g, '')}])} placeholder="450 000 €" style={{ width: '100%', padding: '12px 14px', background: 'rgba(0,0,0,0.2)', border: '1px solid rgba(255,193,7,0.2)', borderRadius: '8px', color: '#fff', fontSize: '14px', outline: 'none' }} />
                              </div>
                              <div>
                                <label style={{ display: 'block', color: 'rgba(255,255,255,0.5)', fontSize: '12px', marginBottom: '6px' }}>Nombre de dons</label>
                                <input type="text" inputMode="numeric" pattern="[0-9]*" onKeyDown={onlyNumbers} value={addStatsMultiData[0]?.dons2023 ? formatNumber(addStatsMultiData[0].dons2023) : ''} onChange={(e) => setAddStatsMultiData([{...addStatsMultiData[0], dons2023: e.target.value.replace(/[^\d]/g, '')}])} placeholder="2 200" style={{ width: '100%', padding: '12px 14px', background: 'rgba(0,0,0,0.2)', border: '1px solid rgba(255,193,7,0.2)', borderRadius: '8px', color: '#fff', fontSize: '14px', outline: 'none' }} />
                              </div>
                            </div>
                          </div>
                          {addStatsExtraYears.includes('2022') && (
                            <div style={{ background: 'rgba(156,39,176,0.05)', borderRadius: '12px', padding: '20px', marginBottom: '16px', border: '1px solid rgba(156,39,176,0.15)' }}>
                              <p style={{ color: '#ce93d8', fontSize: '12px', fontWeight: '600', marginBottom: '16px', textTransform: 'uppercase' }}>📂 Données 2022</p>
                              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '16px' }}>
                                <div><label style={{ display: 'block', color: 'rgba(255,255,255,0.5)', fontSize: '12px', marginBottom: '6px' }}>Collecte</label><input type="text" inputMode="numeric" pattern="[0-9]*" onKeyDown={onlyNumbers} value={addStatsMultiData[0]?.collecte2022 ? formatNumber(addStatsMultiData[0].collecte2022) + ' €' : ''} onChange={(e) => setAddStatsMultiData([{...addStatsMultiData[0], collecte2022: e.target.value.replace(/[^\d]/g, '')}])} placeholder="420 000 €" style={{ width: '100%', padding: '12px 14px', background: 'rgba(0,0,0,0.2)', border: '1px solid rgba(156,39,176,0.2)', borderRadius: '8px', color: '#fff', fontSize: '14px' }} /></div>
                                <div><label style={{ display: 'block', color: 'rgba(255,255,255,0.5)', fontSize: '12px', marginBottom: '6px' }}>Nombre de dons</label><input type="text" inputMode="numeric" pattern="[0-9]*" onKeyDown={onlyNumbers} value={addStatsMultiData[0]?.dons2022 ? formatNumber(addStatsMultiData[0].dons2022) : ''} onChange={(e) => setAddStatsMultiData([{...addStatsMultiData[0], dons2022: e.target.value.replace(/[^\d]/g, '')}])} placeholder="2 100" style={{ width: '100%', padding: '12px 14px', background: 'rgba(0,0,0,0.2)', border: '1px solid rgba(156,39,176,0.2)', borderRadius: '8px', color: '#fff', fontSize: '14px' }} /></div>
                              </div>
                            </div>
                          )}
                          {addStatsExtraYears.includes('2021') && (
                            <div style={{ background: 'rgba(0,217,255,0.05)', borderRadius: '12px', padding: '20px', marginBottom: '16px', border: '1px solid rgba(0,217,255,0.15)' }}>
                              <p style={{ color: '#00d9ff', fontSize: '12px', fontWeight: '600', marginBottom: '16px', textTransform: 'uppercase' }}>📂 Données 2021</p>
                              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '16px' }}>
                                <div><label style={{ display: 'block', color: 'rgba(255,255,255,0.5)', fontSize: '12px', marginBottom: '6px' }}>Collecte</label><input type="text" inputMode="numeric" pattern="[0-9]*" onKeyDown={onlyNumbers} value={addStatsMultiData[0]?.collecte2021 ? formatNumber(addStatsMultiData[0].collecte2021) + ' €' : ''} onChange={(e) => setAddStatsMultiData([{...addStatsMultiData[0], collecte2021: e.target.value.replace(/[^\d]/g, '')}])} placeholder="400 000 €" style={{ width: '100%', padding: '12px 14px', background: 'rgba(0,0,0,0.2)', border: '1px solid rgba(0,217,255,0.2)', borderRadius: '8px', color: '#fff', fontSize: '14px' }} /></div>
                                <div><label style={{ display: 'block', color: 'rgba(255,255,255,0.5)', fontSize: '12px', marginBottom: '6px' }}>Nombre de dons</label><input type="text" inputMode="numeric" pattern="[0-9]*" onKeyDown={onlyNumbers} value={addStatsMultiData[0]?.dons2021 ? formatNumber(addStatsMultiData[0].dons2021) : ''} onChange={(e) => setAddStatsMultiData([{...addStatsMultiData[0], dons2021: e.target.value.replace(/[^\d]/g, '')}])} placeholder="2 000" style={{ width: '100%', padding: '12px 14px', background: 'rgba(0,0,0,0.2)', border: '1px solid rgba(0,217,255,0.2)', borderRadius: '8px', color: '#fff', fontSize: '14px' }} /></div>
                              </div>
                            </div>
                          )}
                          {addStatsExtraYears.includes('2020') && (
                            <div style={{ background: 'rgba(255,82,82,0.05)', borderRadius: '12px', padding: '20px', marginBottom: '16px', border: '1px solid rgba(255,82,82,0.15)' }}>
                              <p style={{ color: '#ff5252', fontSize: '12px', fontWeight: '600', marginBottom: '16px', textTransform: 'uppercase' }}>📂 Données 2020</p>
                              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '16px' }}>
                                <div><label style={{ display: 'block', color: 'rgba(255,255,255,0.5)', fontSize: '12px', marginBottom: '6px' }}>Collecte</label><input type="text" inputMode="numeric" pattern="[0-9]*" onKeyDown={onlyNumbers} value={addStatsMultiData[0]?.collecte2020 ? formatNumber(addStatsMultiData[0].collecte2020) + ' €' : ''} onChange={(e) => setAddStatsMultiData([{...addStatsMultiData[0], collecte2020: e.target.value.replace(/[^\d]/g, '')}])} placeholder="380 000 €" style={{ width: '100%', padding: '12px 14px', background: 'rgba(0,0,0,0.2)', border: '1px solid rgba(255,82,82,0.2)', borderRadius: '8px', color: '#fff', fontSize: '14px' }} /></div>
                                <div><label style={{ display: 'block', color: 'rgba(255,255,255,0.5)', fontSize: '12px', marginBottom: '6px' }}>Nombre de dons</label><input type="text" inputMode="numeric" pattern="[0-9]*" onKeyDown={onlyNumbers} value={addStatsMultiData[0]?.dons2020 ? formatNumber(addStatsMultiData[0].dons2020) : ''} onChange={(e) => setAddStatsMultiData([{...addStatsMultiData[0], dons2020: e.target.value.replace(/[^\d]/g, '')}])} placeholder="1 900" style={{ width: '100%', padding: '12px 14px', background: 'rgba(0,0,0,0.2)', border: '1px solid rgba(255,82,82,0.2)', borderRadius: '8px', color: '#fff', fontSize: '14px' }} /></div>
                              </div>
                            </div>
                          )}
                        </>
                      )}

                      {/* Période 2022 */}
                      {addStatsPeriode === '2022' && (
                        <>
                          <div style={{ background: 'rgba(156,39,176,0.05)', borderRadius: '12px', padding: '20px', marginBottom: '16px', border: '1px solid rgba(156,39,176,0.15)' }}>
                            <p style={{ color: '#ce93d8', fontSize: '12px', fontWeight: '600', marginBottom: '16px', textTransform: 'uppercase' }}>📂 Données 2022</p>
                            <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '16px' }}>
                              <div>
                                <label style={{ display: 'block', color: 'rgba(255,255,255,0.5)', fontSize: '12px', marginBottom: '6px' }}>Collecte *</label>
                                <input type="text" inputMode="numeric" pattern="[0-9]*" onKeyDown={onlyNumbers} value={addStatsMultiData[0]?.collecte2022 ? formatNumber(addStatsMultiData[0].collecte2022) + ' €' : ''} onChange={(e) => setAddStatsMultiData([{...addStatsMultiData[0], collecte2022: e.target.value.replace(/[^\d]/g, '')}])} placeholder="400 000 €" style={{ width: '100%', padding: '12px 14px', background: 'rgba(0,0,0,0.2)', border: '1px solid rgba(156,39,176,0.2)', borderRadius: '8px', color: '#fff', fontSize: '14px', outline: 'none' }} />
                              </div>
                              <div>
                                <label style={{ display: 'block', color: 'rgba(255,255,255,0.5)', fontSize: '12px', marginBottom: '6px' }}>Nombre de dons</label>
                                <input type="text" inputMode="numeric" pattern="[0-9]*" onKeyDown={onlyNumbers} value={addStatsMultiData[0]?.dons2022 ? formatNumber(addStatsMultiData[0].dons2022) : ''} onChange={(e) => setAddStatsMultiData([{...addStatsMultiData[0], dons2022: e.target.value.replace(/[^\d]/g, '')}])} placeholder="2 000" style={{ width: '100%', padding: '12px 14px', background: 'rgba(0,0,0,0.2)', border: '1px solid rgba(156,39,176,0.2)', borderRadius: '8px', color: '#fff', fontSize: '14px', outline: 'none' }} />
                              </div>
                            </div>
                          </div>
                          {addStatsExtraYears.includes('2023') && (
                            <div style={{ background: 'rgba(255,193,7,0.05)', borderRadius: '12px', padding: '20px', marginBottom: '16px', border: '1px solid rgba(255,193,7,0.15)' }}>
                              <p style={{ color: '#ffc107', fontSize: '12px', fontWeight: '600', marginBottom: '16px', textTransform: 'uppercase' }}>📁 Données 2023</p>
                              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '16px' }}>
                                <div><label style={{ display: 'block', color: 'rgba(255,255,255,0.5)', fontSize: '12px', marginBottom: '6px' }}>Collecte</label><input type="text" inputMode="numeric" pattern="[0-9]*" onKeyDown={onlyNumbers} value={addStatsMultiData[0]?.collecte2023 ? formatNumber(addStatsMultiData[0].collecte2023) + ' €' : ''} onChange={(e) => setAddStatsMultiData([{...addStatsMultiData[0], collecte2023: e.target.value.replace(/[^\d]/g, '')}])} placeholder="450 000 €" style={{ width: '100%', padding: '12px 14px', background: 'rgba(0,0,0,0.2)', border: '1px solid rgba(255,193,7,0.2)', borderRadius: '8px', color: '#fff', fontSize: '14px' }} /></div>
                                <div><label style={{ display: 'block', color: 'rgba(255,255,255,0.5)', fontSize: '12px', marginBottom: '6px' }}>Nombre de dons</label><input type="text" inputMode="numeric" pattern="[0-9]*" onKeyDown={onlyNumbers} value={addStatsMultiData[0]?.dons2023 ? formatNumber(addStatsMultiData[0].dons2023) : ''} onChange={(e) => setAddStatsMultiData([{...addStatsMultiData[0], dons2023: e.target.value.replace(/[^\d]/g, '')}])} placeholder="2 200" style={{ width: '100%', padding: '12px 14px', background: 'rgba(0,0,0,0.2)', border: '1px solid rgba(255,193,7,0.2)', borderRadius: '8px', color: '#fff', fontSize: '14px' }} /></div>
                              </div>
                            </div>
                          )}
                          {addStatsExtraYears.includes('2021') && (
                            <div style={{ background: 'rgba(0,217,255,0.05)', borderRadius: '12px', padding: '20px', marginBottom: '16px', border: '1px solid rgba(0,217,255,0.15)' }}>
                              <p style={{ color: '#00d9ff', fontSize: '12px', fontWeight: '600', marginBottom: '16px', textTransform: 'uppercase' }}>📂 Données 2021</p>
                              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '16px' }}>
                                <div><label style={{ display: 'block', color: 'rgba(255,255,255,0.5)', fontSize: '12px', marginBottom: '6px' }}>Collecte</label><input type="text" inputMode="numeric" pattern="[0-9]*" onKeyDown={onlyNumbers} value={addStatsMultiData[0]?.collecte2021 ? formatNumber(addStatsMultiData[0].collecte2021) + ' €' : ''} onChange={(e) => setAddStatsMultiData([{...addStatsMultiData[0], collecte2021: e.target.value.replace(/[^\d]/g, '')}])} placeholder="380 000 €" style={{ width: '100%', padding: '12px 14px', background: 'rgba(0,0,0,0.2)', border: '1px solid rgba(0,217,255,0.2)', borderRadius: '8px', color: '#fff', fontSize: '14px' }} /></div>
                                <div><label style={{ display: 'block', color: 'rgba(255,255,255,0.5)', fontSize: '12px', marginBottom: '6px' }}>Nombre de dons</label><input type="text" inputMode="numeric" pattern="[0-9]*" onKeyDown={onlyNumbers} value={addStatsMultiData[0]?.dons2021 ? formatNumber(addStatsMultiData[0].dons2021) : ''} onChange={(e) => setAddStatsMultiData([{...addStatsMultiData[0], dons2021: e.target.value.replace(/[^\d]/g, '')}])} placeholder="1 900" style={{ width: '100%', padding: '12px 14px', background: 'rgba(0,0,0,0.2)', border: '1px solid rgba(0,217,255,0.2)', borderRadius: '8px', color: '#fff', fontSize: '14px' }} /></div>
                              </div>
                            </div>
                          )}
                          {addStatsExtraYears.includes('2020') && (
                            <div style={{ background: 'rgba(255,82,82,0.05)', borderRadius: '12px', padding: '20px', marginBottom: '16px', border: '1px solid rgba(255,82,82,0.15)' }}>
                              <p style={{ color: '#ff5252', fontSize: '12px', fontWeight: '600', marginBottom: '16px', textTransform: 'uppercase' }}>📂 Données 2020</p>
                              <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '16px' }}>
                                <div><label style={{ display: 'block', color: 'rgba(255,255,255,0.5)', fontSize: '12px', marginBottom: '6px' }}>Collecte</label><input type="text" inputMode="numeric" pattern="[0-9]*" onKeyDown={onlyNumbers} value={addStatsMultiData[0]?.collecte2020 ? formatNumber(addStatsMultiData[0].collecte2020) + ' €' : ''} onChange={(e) => setAddStatsMultiData([{...addStatsMultiData[0], collecte2020: e.target.value.replace(/[^\d]/g, '')}])} placeholder="360 000 €" style={{ width: '100%', padding: '12px 14px', background: 'rgba(0,0,0,0.2)', border: '1px solid rgba(255,82,82,0.2)', borderRadius: '8px', color: '#fff', fontSize: '14px' }} /></div>
                                <div><label style={{ display: 'block', color: 'rgba(255,255,255,0.5)', fontSize: '12px', marginBottom: '6px' }}>Nombre de dons</label><input type="text" inputMode="numeric" pattern="[0-9]*" onKeyDown={onlyNumbers} value={addStatsMultiData[0]?.dons2020 ? formatNumber(addStatsMultiData[0].dons2020) : ''} onChange={(e) => setAddStatsMultiData([{...addStatsMultiData[0], dons2020: e.target.value.replace(/[^\d]/g, '')}])} placeholder="1 800" style={{ width: '100%', padding: '12px 14px', background: 'rgba(0,0,0,0.2)', border: '1px solid rgba(255,82,82,0.2)', borderRadius: '8px', color: '#fff', fontSize: '14px' }} /></div>
                              </div>
                            </div>
                          )}
                        </>
                      )}

                      <button 
                        onClick={async () => {
                          const asso = addStatsMultiData[0];
                          if (!asso?.nom?.trim()) { alert('Veuillez saisir le nom du client'); return; }
                          
                          // Validation selon la période
                          if (addStatsPeriode === '2025') {
                            if (!asso?.collecte2025) { alert('Veuillez saisir au moins la collecte 2025'); return; }
                          } else if (addStatsPeriode === '2024') {
                            if (!asso?.collecte2024) { alert('Veuillez saisir au moins la collecte 2024'); return; }
                          } else if (addStatsPeriode === '2023') {
                            if (!asso?.collecte2023) { alert('Veuillez saisir au moins la collecte 2023'); return; }
                          } else if (addStatsPeriode === '2022') {
                            if (!asso?.collecte2022) { alert('Veuillez saisir au moins la collecte 2022'); return; }
                          }

                          const nomNormalized = asso.nom.trim().toLowerCase().replace(/[^a-z0-9]/g, '');
                          const existingClient = firebaseAssociations.find(a => a.nomNormalized === nomNormalized || a.nom.toLowerCase() === asso.nom.trim().toLowerCase());
                          
                          // Construire les données selon la période
                          const campagneData = { lastUpdate: new Date().toISOString(), updatedBy: currentUser || 'anonymous' };
                          
                          // Année principale
                          if (addStatsPeriode === '2025') {
                            campagneData.collecte2025 = parseFloat(asso.collecte2025) || 0;
                            campagneData.dons2025 = parseFloat(asso.dons2025) || 0;
                          } else if (addStatsPeriode === '2024') {
                            campagneData.collecte2024 = parseFloat(asso.collecte2024) || 0;
                            campagneData.dons2024 = parseFloat(asso.dons2024) || 0;
                          } else if (addStatsPeriode === '2023') {
                            campagneData.collecte2023 = parseFloat(asso.collecte2023) || 0;
                            campagneData.dons2023 = parseFloat(asso.dons2023) || 0;
                          } else if (addStatsPeriode === '2022') {
                            campagneData.collecte2022 = parseFloat(asso.collecte2022) || 0;
                            campagneData.dons2022 = parseFloat(asso.dons2022) || 0;
                          }
                          
                          // Années supplémentaires cochées
                          if (addStatsExtraYears.includes('2024') && asso.collecte2024) { campagneData.collecte2024 = parseFloat(asso.collecte2024) || 0; campagneData.dons2024 = parseFloat(asso.dons2024) || 0; }
                          if (addStatsExtraYears.includes('2023') && asso.collecte2023) { campagneData.collecte2023 = parseFloat(asso.collecte2023) || 0; campagneData.dons2023 = parseFloat(asso.dons2023) || 0; }
                          if (addStatsExtraYears.includes('2022') && asso.collecte2022) { campagneData.collecte2022 = parseFloat(asso.collecte2022) || 0; campagneData.dons2022 = parseFloat(asso.dons2022) || 0; }
                          if (addStatsExtraYears.includes('2021') && asso.collecte2021) { campagneData.collecte2021 = parseFloat(asso.collecte2021) || 0; campagneData.dons2021 = parseFloat(asso.dons2021) || 0; }
                          if (addStatsExtraYears.includes('2020') && asso.collecte2020) { campagneData.collecte2020 = parseFloat(asso.collecte2020) || 0; campagneData.dons2020 = parseFloat(asso.dons2020) || 0; }
                          
                          const dataToSave = { nom: asso.nom.trim(), secteur: asso.secteur, campagne: addStatsCampagne, ...campagneData };

                          if (!existingClient) {
                            setAddStatsPendingData(dataToSave);
                            setAddStatsConfirmName(asso.nom.trim());
                            setAddStatsShowConfirm(true);
                          } else {
                            // Vérifier si des données existent déjà pour les années qu'on veut modifier
                            const existingCampagne = existingClient.campagnes?.[addStatsCampagne] || {};
                            const yearsToUpdate = Object.keys(campagneData).filter(k => k.startsWith('collecte') || k.startsWith('dons'));
                            const conflictingYears = yearsToUpdate.filter(k => existingCampagne[k] && existingCampagne[k] > 0);
                            
                            if (conflictingYears.length > 0) {
                              // Il y a des données existantes - demander confirmation
                              setUpdateConfirmData({
                                client: existingClient,
                                campagneType: addStatsCampagne,
                                existingData: existingCampagne,
                                newData: campagneData,
                                conflictingYears: [...new Set(conflictingYears.map(k => k.replace('collecte', '').replace('dons', '')))]
                              });
                              setShowUpdateConfirm(true);
                            } else {
                              // Pas de conflit - sauvegarder directement
                              setAddStatsSaving(true);
                              try {
                                const mergedCampagneData = { ...existingCampagne, ...campagneData };
                                await updateDoc(doc(db, 'associations_data', existingClient.id), { [`campagnes.${addStatsCampagne}`]: mergedCampagneData, lastUpdate: new Date().toISOString() });
                                showSuccessModal('Données ajoutées !', 'Les données ont été enregistrées avec succès');
                                setAddStatsStep(1); setAddStatsCampagne(''); setAddStatsMode(''); setAddStatsMultiData([]); setAddStatsPeriode('2025'); setAddStatsExtraYears([]);
                              } catch (error) { showErrorModal('Erreur', error.message); }
                              setAddStatsSaving(false);
                            }
                          }
                        }}
                        disabled={addStatsSaving}
                        style={{ width: '100%', padding: '16px', background: 'linear-gradient(135deg, #4caf50, #8bc34a)', border: 'none', borderRadius: '12px', color: '#fff', fontSize: '16px', fontWeight: '600', cursor: 'pointer', display: 'flex', alignItems: 'center', justifyContent: 'center', gap: '10px' }}
                      >
                        {addStatsSaving ? (<><div style={{ width: '20px', height: '20px', border: '2px solid #fff', borderTopColor: 'transparent', borderRadius: '50%', animation: 'spin 1s linear infinite' }}></div>Enregistrement...</>) : (<><span>💾</span> Enregistrer dans Firebase</>)}
                      </button>
                    </div>
                  )}

                  {/* MODE MULTI-ASSOS (image ou manuel) */}
                  {addStatsMultiData.length > 1 && (
                    <div style={{ background: 'rgba(255,255,255,0.03)', borderRadius: '20px', padding: '32px', border: '1px solid rgba(255,255,255,0.06)' }}>
                      <h2 style={{ fontSize: '22px', marginBottom: '8px', color: '#fff' }}>{addStatsMode === 'image' ? 'Vérifiez les données extraites' : 'Saisir les données'} ({addStatsMultiData.length} clients)</h2>
                      <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '14px', marginBottom: '28px' }}>
                        Campagne {addStatsCampagne === 'fa' ? 'FA' : addStatsCampagne === 'ifi' ? 'IFI' : 'Annuelle'} 2025 vs 2024
                      </p>

                      {addStatsMultiData.map((asso, index) => (
                        <div key={asso.id || index} style={{ background: 'rgba(0,0,0,0.2)', borderRadius: '12px', padding: '20px', marginBottom: '16px', border: asso.isNewClient ? '2px solid rgba(255,193,7,0.3)' : '1px solid rgba(255,255,255,0.06)' }}>
                          <div style={{ display: 'flex', alignItems: 'center', gap: '12px', marginBottom: '16px', flexWrap: 'wrap' }}>
                            <span style={{ background: asso.isNewClient ? 'linear-gradient(135deg, #ffc107, #ff9800)' : addStatsMode === 'image' ? 'linear-gradient(135deg, #00d9ff, #0099ff)' : 'linear-gradient(135deg, #4caf50, #8bc34a)', width: '32px', height: '32px', borderRadius: '50%', display: 'flex', alignItems: 'center', justifyContent: 'center', fontSize: '14px', fontWeight: '700', color: '#fff' }}>{asso.isNewClient ? '🆕' : index + 1}</span>
                            
                            <select 
                              value={asso.clientId || ''} 
                              onChange={(e) => { 
                                const newData = [...addStatsMultiData]; 
                                const selectedId = e.target.value;
                                if (selectedId === '__new__') {
                                  newData[index] = {...newData[index], clientId: '__new__', nom: '', secteur: CATEGORIES[0], isNewClient: true};
                                } else if (selectedId) {
                                  const client = firebaseAssociations.find(a => a.id === selectedId);
                                  newData[index] = {...newData[index], clientId: selectedId, nom: client?.nom || '', secteur: client?.secteur || CATEGORIES[0], isNewClient: false};
                                } else {
                                  newData[index] = {...newData[index], clientId: '', nom: '', secteur: CATEGORIES[0], isNewClient: false};
                                }
                                setAddStatsMultiData(newData);
                                setValidationErrors(v => ({...v, [`${index}_client`]: false}));
                              }} 
                              style={{ flex: 1, minWidth: '200px', padding: '12px 14px', background: validationErrors[`${index}_client`] ? 'rgba(255,82,82,0.15)' : 'rgba(255,255,255,0.05)', border: validationErrors[`${index}_client`] ? '2px solid #ff5252' : asso.isNewClient ? '2px solid rgba(255,193,7,0.3)' : '1px solid rgba(255,255,255,0.1)', borderRadius: '8px', color: '#fff', fontSize: '14px', cursor: 'pointer' }}
                            >
                              <option value="">-- Sélectionner --</option>
                              {firebaseAssociations.map(a => <option key={a.id} value={a.id}>{a.nom}</option>)}
                              <option value="__new__">➕ Nouveau client...</option>
                            </select>
                            
                            {asso.isNewClient && (
                              <>
                                <input type="text" placeholder="Nom du nouveau client" value={asso.nom || ''} onChange={(e) => { const newData = [...addStatsMultiData]; newData[index].nom = e.target.value; setAddStatsMultiData(newData); setValidationErrors(v => ({...v, [`${index}_nom`]: false})); }} style={{ flex: 1, minWidth: '180px', padding: '12px 14px', background: validationErrors[`${index}_nom`] ? 'rgba(255,82,82,0.15)' : 'rgba(255,193,7,0.1)', border: validationErrors[`${index}_nom`] ? '2px solid #ff5252' : '2px solid rgba(255,193,7,0.3)', borderRadius: '8px', color: '#fff', fontSize: '14px', fontWeight: '500' }} />
                                <select value={asso.secteur || CATEGORIES[0]} onChange={(e) => { const newData = [...addStatsMultiData]; newData[index].secteur = e.target.value; setAddStatsMultiData(newData); }} style={{ padding: '12px 14px', background: 'rgba(255,193,7,0.1)', border: '2px solid rgba(255,193,7,0.3)', borderRadius: '8px', color: '#fff', fontSize: '13px', cursor: 'pointer' }}>
                                  {CATEGORIES.map(cat => <option key={cat} value={cat}>{cat}</option>)}
                                </select>
                              </>
                            )}
                            
                            {!asso.isNewClient && asso.clientId && asso.clientId !== '__new__' && (
                              <span style={{ background: 'rgba(0,217,255,0.1)', color: '#00d9ff', padding: '8px 12px', borderRadius: '8px', fontSize: '12px' }}>{asso.secteur}</span>
                            )}
                          </div>
                          
                          {asso.isNewClient && (
                            <div style={{ background: 'rgba(255,193,7,0.05)', borderRadius: '8px', padding: '10px 12px', marginBottom: '12px', display: 'flex', alignItems: 'center', gap: '8px' }}>
                              <span>⚠️</span>
                              <p style={{ color: 'rgba(255,255,255,0.6)', fontSize: '11px', margin: 0 }}>Ce nouveau client sera créé dans la base de données</p>
                            </div>
                          )}
                          
                          <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(130px, 1fr))', gap: '12px' }}>
                            <div>
                              <label style={{ display: 'block', color: validationErrors[`${index}_collecte2024`] ? '#ff5252' : '#00d9ff', fontSize: '11px', marginBottom: '4px' }}>Collecte 2024 *</label>
                              <input type="text" inputMode="numeric" pattern="[0-9]*" onKeyDown={onlyNumbers} placeholder="0 €" value={asso.collecte2024 ? formatNumber(asso.collecte2024) + ' €' : ''} onChange={(e) => { const newData = [...addStatsMultiData]; newData[index].collecte2024 = e.target.value.replace(/[^\d]/g, ''); setAddStatsMultiData(newData); setValidationErrors(v => ({...v, [`${index}_collecte2024`]: false})); }} style={{ width: '100%', padding: '10px', background: validationErrors[`${index}_collecte2024`] ? 'rgba(255,82,82,0.15)' : 'rgba(0,217,255,0.1)', border: validationErrors[`${index}_collecte2024`] ? '2px solid #ff5252' : '1px solid rgba(0,217,255,0.3)', borderRadius: '6px', color: '#fff', fontSize: '13px' }} />
                            </div>
                            <div>
                              <label style={{ display: 'block', color: '#00d9ff', fontSize: '11px', marginBottom: '4px' }}>Dons 2024</label>
                              <input type="text" inputMode="numeric" pattern="[0-9]*" onKeyDown={onlyNumbers} placeholder="0" value={asso.dons2024 ? formatNumber(asso.dons2024) : ''} onChange={(e) => { const newData = [...addStatsMultiData]; newData[index].dons2024 = e.target.value.replace(/[^\d]/g, ''); setAddStatsMultiData(newData); }} style={{ width: '100%', padding: '10px', background: 'rgba(0,217,255,0.1)', border: '1px solid rgba(0,217,255,0.3)', borderRadius: '6px', color: '#fff', fontSize: '13px' }} />
                            </div>
                            <div>
                              <label style={{ display: 'block', color: validationErrors[`${index}_collecte2025`] ? '#ff5252' : '#4caf50', fontSize: '11px', marginBottom: '4px' }}>Collecte 2025 *</label>
                              <input type="text" inputMode="numeric" pattern="[0-9]*" onKeyDown={onlyNumbers} placeholder="0 €" value={asso.collecte2025 ? formatNumber(asso.collecte2025) + ' €' : ''} onChange={(e) => { const newData = [...addStatsMultiData]; newData[index].collecte2025 = e.target.value.replace(/[^\d]/g, ''); setAddStatsMultiData(newData); setValidationErrors(v => ({...v, [`${index}_collecte2025`]: false})); }} style={{ width: '100%', padding: '10px', background: validationErrors[`${index}_collecte2025`] ? 'rgba(255,82,82,0.15)' : 'rgba(76,175,80,0.1)', border: validationErrors[`${index}_collecte2025`] ? '2px solid #ff5252' : '1px solid rgba(76,175,80,0.3)', borderRadius: '6px', color: '#fff', fontSize: '13px' }} />
                            </div>
                            <div>
                              <label style={{ display: 'block', color: '#4caf50', fontSize: '11px', marginBottom: '4px' }}>Dons 2025</label>
                              <input type="text" inputMode="numeric" pattern="[0-9]*" onKeyDown={onlyNumbers} placeholder="0" value={asso.dons2025 ? formatNumber(asso.dons2025) : ''} onChange={(e) => { const newData = [...addStatsMultiData]; newData[index].dons2025 = e.target.value.replace(/[^\d]/g, ''); setAddStatsMultiData(newData); }} style={{ width: '100%', padding: '10px', background: 'rgba(76,175,80,0.1)', border: '1px solid rgba(76,175,80,0.3)', borderRadius: '6px', color: '#fff', fontSize: '13px' }} />
                            </div>
                          </div>
                        </div>
                      ))}

                      <button 
                        onClick={async () => {
                          // VALIDATION DES CHAMPS
                          const errors = {};
                          const errorMessages = [];
                          
                          addStatsMultiData.forEach((asso, index) => {
                            if (!asso.clientId || asso.clientId === '') {
                              errors[`${index}_client`] = true;
                              errorMessages.push(`Ligne ${index + 1} : Client non sélectionné`);
                            }
                            if (asso.clientId === '__new__' && !asso.nom?.trim()) {
                              errors[`${index}_nom`] = true;
                              errorMessages.push(`Ligne ${index + 1} : Nom du nouveau client manquant`);
                            }
                            if (!asso.collecte2024 || asso.collecte2024 === '0' || asso.collecte2024 === '') {
                              errors[`${index}_collecte2024`] = true;
                              errorMessages.push(`Ligne ${index + 1} : Collecte 2024 manquante`);
                            }
                            if (!asso.collecte2025 || asso.collecte2025 === '0' || asso.collecte2025 === '') {
                              errors[`${index}_collecte2025`] = true;
                              errorMessages.push(`Ligne ${index + 1} : Collecte 2025 manquante`);
                            }
                          });
                          
                          if (Object.keys(errors).length > 0) {
                            setValidationErrors(errors);
                            showErrorModal('Champs obligatoires manquants', 'Veuillez compléter tous les champs marqués en rouge.', errorMessages);
                            return;
                          }
                          setValidationErrors({});
                          
                          const validAssos = addStatsMultiData.filter(a => (a.clientId && a.clientId !== '__new__') || (a.isNewClient && a.nom?.trim()));
                          if (validAssos.length === 0) { 
                            showErrorModal('Aucun client', 'Veuillez sélectionner au moins un client.'); 
                            return; 
                          }
                          
                          // Séparer les clients existants et les nouveaux
                          const newClients = validAssos.filter(a => a.isNewClient && a.nom?.trim());
                          const existingClients = validAssos.filter(a => a.clientId && a.clientId !== '__new__' && !a.isNewClient).map(a => ({ ...a, existingId: a.clientId }));
                          
                          // Vérifier si des clients existants ont déjà des données pour cette campagne
                          const clientsWithExistingData = [];
                          for (const client of existingClients) {
                            const firebaseClient = firebaseAssociations.find(fa => fa.id === client.existingId);
                            if (firebaseClient && firebaseClient.campagnes && firebaseClient.campagnes[addStatsCampagne]) {
                              const existingCampagne = firebaseClient.campagnes[addStatsCampagne];
                              // Vérifier quelles années ont des données
                              const conflictingYears = [];
                              if (existingCampagne.collecte2024 && client.collecte2024) conflictingYears.push('2024');
                              if (existingCampagne.collecte2025 && client.collecte2025) conflictingYears.push('2025');
                              if (existingCampagne.collecte2023 && client.collecte2023) conflictingYears.push('2023');
                              if (existingCampagne.collecte2022 && client.collecte2022) conflictingYears.push('2022');
                              
                              if (conflictingYears.length > 0) {
                                clientsWithExistingData.push({
                                  ...client,
                                  nom: firebaseClient.nom,
                                  conflictingYears,
                                  existingData: existingCampagne
                                });
                              }
                            }
                          }
                          
                          // Fonction pour sauvegarder après confirmation
                          const proceedWithSave = async () => {
                            // S'il y a des nouveaux clients, demander confirmation
                            if (newClients.length > 0) {
                              setAddStatsPendingData({ newClients: newClients.map(a => ({ ...a, confirmedName: a.nom.trim() })), existingClients });
                              setAddStatsShowConfirm(true);
                            } else {
                              // Que des clients existants, sauvegarder directement
                              setAddStatsSaving(true);
                              let saved = 0, errors = 0;
                              
                              for (const asso of existingClients) {
                                try {
                                  const campagneData = { 
                                    collecte2024: parseFloat(asso.collecte2024) || 0, 
                                    collecte2025: parseFloat(asso.collecte2025) || 0, 
                                    dons2024: parseFloat(asso.dons2024) || 0, 
                                    dons2025: parseFloat(asso.dons2025) || 0,
                                    collecte2023: parseFloat(asso.collecte2023) || 0,
                                    dons2023: parseFloat(asso.dons2023) || 0,
                                    collecte2022: parseFloat(asso.collecte2022) || 0,
                                    dons2022: parseFloat(asso.dons2022) || 0,
                                    evolution: ((parseFloat(asso.collecte2025) - parseFloat(asso.collecte2024)) / parseFloat(asso.collecte2024) * 100).toFixed(1), 
                                    lastUpdate: new Date().toISOString(), 
                                    updatedBy: currentUser?.email || 'anonymous' 
                                  };
                                  await updateDoc(doc(db, 'associations_data', asso.existingId), { [`campagnes.${addStatsCampagne}`]: campagneData, lastUpdate: new Date().toISOString() });
                                  saved++;
                                } catch (e) { errors++; console.error(e); }
                              }
                              
                              showSuccessModal(
                                'Enregistrement réussi !',
                                `${saved} client${saved > 1 ? 's' : ''} mis à jour${errors > 0 ? ` (${errors} erreur${errors > 1 ? 's' : ''})` : ''}`
                              );
                              setAddStatsStep(1); setAddStatsCampagne(''); setAddStatsMode(''); setAddStatsMultiData([]); setAddStatsNbAssos(1);
                              setAddStatsSaving(false);
                            }
                          };
                          
                          // S'il y a des données existantes, demander confirmation avec le modal
                          if (clientsWithExistingData.length > 0) {
                            const details = clientsWithExistingData.map(c => `${c.nom} (${c.conflictingYears.join(', ')})`);
                            const campagneName = addStatsCampagne === 'fa' ? 'Fin d\'année' : addStatsCampagne === 'ifi' ? 'IFI' : 'Annuelle';
                            showConfirmModal(
                              'Données existantes détectées',
                              `Les clients suivants ont déjà des données pour la campagne ${campagneName}. Voulez-vous écraser ?`,
                              details,
                              proceedWithSave
                            );
                          } else {
                            // Pas de conflit, sauvegarder directement
                            proceedWithSave();
                          }
                        }}
                        disabled={addStatsSaving}
                        style={{ width: '100%', padding: '16px', background: 'linear-gradient(135deg, #4caf50, #8bc34a)', border: 'none', borderRadius: '12px', color: '#fff', fontSize: '16px', fontWeight: '600', cursor: 'pointer', display: 'flex', alignItems: 'center', justifyContent: 'center', gap: '10px' }}
                      >
                        {addStatsSaving ? (<><div style={{ width: '20px', height: '20px', border: '2px solid #fff', borderTopColor: 'transparent', borderRadius: '50%', animation: 'spin 1s linear infinite' }}></div>Enregistrement...</>) : (<><span>💾</span> Enregistrer {addStatsMultiData.filter(a => a.nom?.trim() && a.collecte2024 && a.collecte2025).length} client(s) dans Firebase</>)}
                      </button>
                    </div>
                  )}
                </div>
              )}

              {/* POPUP CONFIRMATION MISE À JOUR DONNÉES EXISTANTES */}
              {showUpdateConfirm && updateConfirmData && (
                <div style={{ position: 'fixed', top: 0, left: 0, right: 0, bottom: 0, background: 'rgba(0,0,0,0.85)', display: 'flex', alignItems: 'center', justifyContent: 'center', zIndex: 9999, padding: '20px', overflow: 'auto' }}>
                  <div style={{ background: '#1a1a2e', borderRadius: '20px', padding: '32px', maxWidth: '650px', width: '100%', border: '1px solid rgba(255,152,0,0.3)', maxHeight: '90vh', overflow: 'auto' }}>
                    <div style={{ textAlign: 'center', marginBottom: '24px' }}>
                      <div style={{ fontSize: '48px', marginBottom: '16px' }}>⚠️</div>
                      <h3 style={{ color: '#ffb74d', fontSize: '20px', margin: '0 0 8px' }}>
                        Données existantes détectées
                      </h3>
                      <p style={{ color: 'rgba(255,255,255,0.6)', fontSize: '14px', margin: 0 }}>
                        <strong>{updateConfirmData.client.nom}</strong> a déjà des données pour {updateConfirmData.conflictingYears.join(', ')}
                      </p>
                    </div>

                    <div style={{ background: 'rgba(255,152,0,0.1)', borderRadius: '12px', padding: '20px', marginBottom: '20px', border: '1px solid rgba(255,152,0,0.2)' }}>
                      <p style={{ color: '#ffb74d', fontSize: '13px', fontWeight: '600', margin: '0 0 16px' }}>📊 Comparaison des données :</p>
                      
                      <div style={{ display: 'grid', gap: '12px' }}>
                        {updateConfirmData.conflictingYears.map(year => (
                          <div key={year} style={{ display: 'grid', gridTemplateColumns: '80px 1fr 1fr', gap: '12px', alignItems: 'center' }}>
                            <span style={{ color: '#fff', fontWeight: '600', fontSize: '14px' }}>{year}</span>
                            <div style={{ background: 'rgba(255,82,82,0.15)', borderRadius: '8px', padding: '10px', border: '1px solid rgba(255,82,82,0.3)' }}>
                              <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '10px', margin: '0 0 4px' }}>ACTUEL</p>
                              <p style={{ color: '#ff5252', fontSize: '14px', fontWeight: '600', margin: 0 }}>
                                {formatMontant(updateConfirmData.existingData[`collecte${year}`] || 0)}
                              </p>
                              {updateConfirmData.existingData[`dons${year}`] > 0 && (
                                <p style={{ color: 'rgba(255,255,255,0.4)', fontSize: '11px', margin: '4px 0 0' }}>
                                  {formatNumber(updateConfirmData.existingData[`dons${year}`])} dons
                                </p>
                              )}
                            </div>
                            <div style={{ background: 'rgba(76,175,80,0.15)', borderRadius: '8px', padding: '10px', border: '1px solid rgba(76,175,80,0.3)' }}>
                              <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '10px', margin: '0 0 4px' }}>NOUVEAU</p>
                              <p style={{ color: '#4caf50', fontSize: '14px', fontWeight: '600', margin: 0 }}>
                                {formatMontant(updateConfirmData.newData[`collecte${year}`] || 0)}
                              </p>
                              {updateConfirmData.newData[`dons${year}`] > 0 && (
                                <p style={{ color: 'rgba(255,255,255,0.4)', fontSize: '11px', margin: '4px 0 0' }}>
                                  {formatNumber(updateConfirmData.newData[`dons${year}`])} dons
                                </p>
                              )}
                            </div>
                          </div>
                        ))}
                      </div>
                    </div>

                    <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '13px', textAlign: 'center', marginBottom: '24px' }}>
                      Voulez-vous remplacer les données existantes par les nouvelles ?
                    </p>

                    <div style={{ display: 'flex', gap: '12px' }}>
                      <button 
                        onClick={() => { setShowUpdateConfirm(false); setUpdateConfirmData(null); }}
                        style={{ flex: 1, padding: '14px', background: 'rgba(255,255,255,0.1)', border: 'none', borderRadius: '10px', color: '#fff', fontSize: '14px', cursor: 'pointer' }}
                      >
                        ❌ Annuler
                      </button>
                      <button 
                        onClick={async () => {
                          setAddStatsSaving(true);
                          try {
                            const mergedCampagneData = { ...updateConfirmData.existingData, ...updateConfirmData.newData };
                            await updateDoc(doc(db, 'associations_data', updateConfirmData.client.id), { 
                              [`campagnes.${updateConfirmData.campagneType}`]: mergedCampagneData, 
                              lastUpdate: new Date().toISOString() 
                            });
                            showSuccessModal('Mise à jour réussie !', 'Les données ont été mises à jour');
                            setShowUpdateConfirm(false); 
                            setUpdateConfirmData(null);
                            setAddStatsStep(1); setAddStatsCampagne(''); setAddStatsMode(''); setAddStatsMultiData([]); setAddStatsPeriode('2025'); setAddStatsExtraYears([]);
                          } catch (error) { showErrorModal('Erreur', error.message); }
                          setAddStatsSaving(false);
                        }}
                        disabled={addStatsSaving}
                        style={{ flex: 2, padding: '14px', background: 'linear-gradient(135deg, #ff9800, #f57c00)', border: 'none', borderRadius: '10px', color: '#fff', fontSize: '14px', fontWeight: '600', cursor: 'pointer', display: 'flex', alignItems: 'center', justifyContent: 'center', gap: '8px' }}
                      >
                        {addStatsSaving ? 'Mise à jour...' : '✅ Confirmer et remplacer'}
                      </button>
                    </div>
                  </div>
                </div>
              )}

              {/* POPUP CONFIRMATION NOUVEAU(X) CLIENT(S) */}
              {addStatsShowConfirm && (
                <div style={{ position: 'fixed', top: 0, left: 0, right: 0, bottom: 0, background: 'rgba(0,0,0,0.8)', display: 'flex', alignItems: 'center', justifyContent: 'center', zIndex: 9999, padding: '20px', overflow: 'auto' }}>
                  <div style={{ background: '#1a1a2e', borderRadius: '20px', padding: '32px', maxWidth: '600px', width: '100%', border: '1px solid rgba(255,255,255,0.1)', maxHeight: '90vh', overflow: 'auto' }}>
                    <div style={{ textAlign: 'center', marginBottom: '24px' }}>
                      <div style={{ fontSize: '48px', marginBottom: '16px' }}>🆕</div>
                      <h3 style={{ color: '#fff', fontSize: '20px', margin: '0 0 8px' }}>
                        {addStatsPendingData?.newClients ? `${addStatsPendingData.newClients.length} nouveau(x) client(s) détecté(s)` : 'Nouveau client détecté'}
                      </h3>
                      <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '14px', margin: 0 }}>
                        {addStatsPendingData?.newClients ? 'Vérifiez et confirmez les noms avant création' : 'Ce client n\'existe pas encore dans la base de données'}
                      </p>
                      {addStatsPendingData?.existingClients?.length > 0 && (
                        <p style={{ color: '#4caf50', fontSize: '13px', margin: '8px 0 0' }}>
                          ✓ {addStatsPendingData.existingClients.length} client(s) existant(s) seront mis à jour
                        </p>
                      )}
                    </div>

                    {/* Mode multi-clients */}
                    {addStatsPendingData?.newClients && (
                      <div style={{ marginBottom: '24px' }}>
                        <label style={{ display: 'block', color: 'rgba(255,255,255,0.7)', fontSize: '13px', marginBottom: '12px' }}>Confirmez ou modifiez les noms :</label>
                        {addStatsPendingData.newClients.map((client, index) => (
                          <div key={index} style={{ display: 'flex', alignItems: 'center', gap: '12px', marginBottom: '12px' }}>
                            <span style={{ background: 'linear-gradient(135deg, #00d9ff, #0099ff)', width: '28px', height: '28px', borderRadius: '50%', display: 'flex', alignItems: 'center', justifyContent: 'center', fontSize: '12px', fontWeight: '700', color: '#fff', flexShrink: 0 }}>{index + 1}</span>
                            <input 
                              type="text" 
                              value={client.confirmedName} 
                              onChange={(e) => {
                                const updated = [...addStatsPendingData.newClients];
                                updated[index].confirmedName = e.target.value;
                                setAddStatsPendingData({ ...addStatsPendingData, newClients: updated });
                              }} 
                              style={{ flex: 1, padding: '12px 14px', background: 'rgba(255,255,255,0.05)', border: '2px solid rgba(0,217,255,0.3)', borderRadius: '10px', color: '#fff', fontSize: '14px', outline: 'none', fontWeight: '500' }} 
                            />
                            <span style={{ color: 'rgba(255,255,255,0.4)', fontSize: '11px', flexShrink: 0 }}>{client.secteur}</span>
                          </div>
                        ))}
                      </div>
                    )}

                    {/* Mode single client (ancien comportement) */}
                    {!addStatsPendingData?.newClients && addStatsPendingData?.nom && (
                      <div style={{ marginBottom: '24px' }}>
                        <label style={{ display: 'block', color: 'rgba(255,255,255,0.7)', fontSize: '13px', marginBottom: '8px' }}>Confirmez ou modifiez le nom du client :</label>
                        <input type="text" value={addStatsConfirmName} onChange={(e) => setAddStatsConfirmName(e.target.value)} style={{ width: '100%', padding: '14px 16px', background: 'rgba(255,255,255,0.05)', border: '2px solid rgba(0,217,255,0.3)', borderRadius: '10px', color: '#fff', fontSize: '16px', outline: 'none', textAlign: 'center', fontWeight: '600' }} />
                      </div>
                    )}

                    <div style={{ display: 'flex', gap: '12px' }}>
                      <button onClick={() => { setAddStatsShowConfirm(false); setAddStatsPendingData(null); }} style={{ flex: 1, padding: '14px', background: 'rgba(255,255,255,0.1)', border: 'none', borderRadius: '10px', color: '#fff', fontSize: '14px', cursor: 'pointer' }}>Annuler</button>
                      <button 
                        onClick={async () => {
                          setAddStatsSaving(true);
                          
                          // Mode multi-clients
                          if (addStatsPendingData?.newClients) {
                            let saved = 0, created = 0, errors = 0;
                            
                            // Sauvegarder les clients existants
                            for (const asso of (addStatsPendingData.existingClients || [])) {
                              try {
                                const campagneData = { collecte2024: parseFloat(asso.collecte2024) || 0, collecte2025: parseFloat(asso.collecte2025) || 0, dons2024: parseFloat(asso.dons2024) || 0, dons2025: parseFloat(asso.dons2025) || 0, evolution: ((parseFloat(asso.collecte2025) - parseFloat(asso.collecte2024)) / parseFloat(asso.collecte2024) * 100).toFixed(1), lastUpdate: new Date().toISOString(), updatedBy: currentUser || 'anonymous' };
                                await updateDoc(doc(db, 'associations_data', asso.existingId), { [`campagnes.${addStatsCampagne}`]: campagneData, lastUpdate: new Date().toISOString() });
                                saved++;
                              } catch (e) { errors++; console.error(e); }
                            }
                            
                            // Créer les nouveaux clients
                            for (const asso of addStatsPendingData.newClients) {
                              if (!asso.confirmedName?.trim()) continue;
                              try {
                                const nomNormalized = asso.confirmedName.trim().toLowerCase().replace(/[^a-z0-9]/g, '');
                                const campagneData = { collecte2024: parseFloat(asso.collecte2024) || 0, collecte2025: parseFloat(asso.collecte2025) || 0, dons2024: parseFloat(asso.dons2024) || 0, dons2025: parseFloat(asso.dons2025) || 0, evolution: ((parseFloat(asso.collecte2025) - parseFloat(asso.collecte2024)) / parseFloat(asso.collecte2024) * 100).toFixed(1), lastUpdate: new Date().toISOString(), updatedBy: currentUser || 'anonymous' };
                                await addDoc(collection(db, 'associations_data'), { nom: asso.confirmedName.trim(), nomNormalized, secteur: asso.secteur, campagnes: { [addStatsCampagne]: campagneData }, createdAt: new Date().toISOString(), lastUpdate: new Date().toISOString(), createdBy: currentUser || 'anonymous' });
                                created++;
                              } catch (e) { errors++; console.error(e); }
                            }
                            
                            showSuccessModal('Enregistrement réussi !', `${saved} client(s) mis à jour, ${created} nouveau(x) créé(s)${errors > 0 ? `, ${errors} erreur(s)` : ''}`);
                            setAddStatsShowConfirm(false); setAddStatsPendingData(null); setAddStatsStep(1); setAddStatsCampagne(''); setAddStatsMode(''); setAddStatsMultiData([]); setAddStatsNbAssos(1);
                          } 
                          // Mode single client
                          else if (addStatsPendingData?.nom) {
                            try {
                              const nomNormalized = addStatsConfirmName.trim().toLowerCase().replace(/[^a-z0-9]/g, '');
                              // Utiliser directement les données préparées (contient déjà les bonnes années)
                              const { nom, secteur, campagne, ...campagneFields } = addStatsPendingData;
                              const campagneData = { ...campagneFields };
                              await addDoc(collection(db, 'associations_data'), { nom: addStatsConfirmName.trim(), nomNormalized: nomNormalized, secteur: addStatsPendingData.secteur, campagnes: { [addStatsPendingData.campagne]: campagneData }, createdAt: new Date().toISOString(), lastUpdate: new Date().toISOString(), createdBy: currentUser || 'anonymous' });
                              showSuccessModal('Client créé !', 'Nouveau client créé avec succès');
                              setAddStatsShowConfirm(false); setAddStatsPendingData(null); setAddStatsStep(1); setAddStatsCampagne(''); setAddStatsMode(''); setAddStatsMultiData([]); setAddStatsPeriode('2025vs2024'); setAddStatsExtraYears([]);
                            } catch (error) { console.error('Erreur Firebase:', error); showErrorModal('Erreur', 'Erreur lors de la création du client'); }
                          }
                          
                          setAddStatsSaving(false);
                        }}
                        disabled={addStatsSaving}
                        style={{ flex: 2, padding: '14px', background: 'linear-gradient(135deg, #4caf50, #8bc34a)', border: 'none', borderRadius: '10px', color: '#fff', fontSize: '14px', fontWeight: '600', cursor: 'pointer', display: 'flex', alignItems: 'center', justifyContent: 'center', gap: '8px' }}
                      >
                        {addStatsSaving ? 'Enregistrement...' : `✅ Confirmer et créer ${addStatsPendingData?.newClients ? addStatsPendingData.newClients.length + ' client(s)' : ''}`}
                      </button>
                    </div>
                  </div>
                </div>
              )}
            </>
          )}
          {activeTab === 'associations' && (
            <>
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '8px' }}>
                <h2 style={{ fontSize: '24px', margin: 0 }}>📋 Mes clients</h2>
                <span style={{ background: 'rgba(255,152,0,0.15)', color: '#ffb74d', padding: '6px 12px', borderRadius: '8px', fontSize: '12px', fontWeight: '600' }}>🔥 Firebase • {firebaseAssociations.length} client{firebaseAssociations.length > 1 ? 's' : ''}</span>
              </div>
              <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '13px', marginBottom: '16px' }}>Données collectées via "Créer mon benchmark" - classées par client</p>

              {/* Filtres : recherche par nom + secteur */}
              <div style={{ display: 'flex', alignItems: 'center', gap: '16px', marginBottom: '24px', flexWrap: 'wrap' }}>
                <div style={{ position: 'relative', flex: '1', minWidth: '250px' }}>
                  <input 
                    type="text"
                    placeholder="🔍 Rechercher un client par nom..."
                    value={searchClient}
                    onChange={(e) => setSearchClient(e.target.value)}
                    style={{ width: '100%', padding: '12px 16px', paddingLeft: '16px', background: 'rgba(255,255,255,0.05)', border: '1px solid rgba(0,217,255,0.3)', borderRadius: '10px', color: '#fff', fontSize: '14px' }}
                  />
                  {searchClient && (
                    <button 
                      onClick={() => setSearchClient('')}
                      style={{ position: 'absolute', right: '12px', top: '50%', transform: 'translateY(-50%)', background: 'none', border: 'none', color: 'rgba(255,255,255,0.5)', cursor: 'pointer', fontSize: '16px' }}
                    >✕</button>
                  )}
                </div>
                <select 
                  value={filterCategorie} 
                  onChange={(e) => setFilterCategorie(e.target.value)} 
                  style={{ padding: '12px 16px', background: 'rgba(255,255,255,0.05)', border: '1px solid rgba(255,255,255,0.1)', borderRadius: '10px', color: '#fff', fontSize: '14px', cursor: 'pointer', minWidth: '180px' }}
                >
                  <option value="all">Tous secteurs</option>
                  {CATEGORIES.map(cat => <option key={cat} value={cat}>{cat}</option>)}
                </select>
                <span style={{ color: 'rgba(255,255,255,0.5)', fontSize: '13px' }}>
                  {firebaseAssociations.filter(a => (filterCategorie === 'all' || a.secteur === filterCategorie) && (!searchClient || a.nom.toLowerCase().includes(searchClient.toLowerCase()))).length} client{firebaseAssociations.filter(a => (filterCategorie === 'all' || a.secteur === filterCategorie) && (!searchClient || a.nom.toLowerCase().includes(searchClient.toLowerCase()))).length > 1 ? 's' : ''} trouvé{firebaseAssociations.filter(a => (filterCategorie === 'all' || a.secteur === filterCategorie) && (!searchClient || a.nom.toLowerCase().includes(searchClient.toLowerCase()))).length > 1 ? 's' : ''}
                </span>
              </div>

              {firebaseAssosLoading ? (
                <div style={{ textAlign: 'center', padding: '60px', color: 'rgba(255,255,255,0.5)' }}>
                  <div style={{ width: '32px', height: '32px', border: '3px solid #00d9ff', borderTopColor: 'transparent', borderRadius: '50%', animation: 'spin 1s linear infinite', margin: '0 auto 16px' }}></div>
                  Chargement des clients...
                </div>
              ) : firebaseAssociations.length === 0 ? (
                <div style={{ textAlign: 'center', padding: '60px', background: 'rgba(255,255,255,0.02)', borderRadius: '16px', border: '2px dashed rgba(255,255,255,0.1)' }}>
                  <div style={{ fontSize: '48px', marginBottom: '16px' }}>📭</div>
                  <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '16px', margin: '0 0 8px' }}>Aucun client enregistré</p>
                  <p style={{ color: 'rgba(255,255,255,0.3)', fontSize: '13px', margin: 0 }}>Allez dans "Créer mon benchmark" et sauvegardez pour ajouter des clients</p>
                </div>
              ) : (
                <div style={{ display: 'flex', flexDirection: 'column', gap: '16px' }}>
                  {firebaseAssociations
                    .filter(asso => (filterCategorie === 'all' || asso.secteur === filterCategorie) && (!searchClient || asso.nom.toLowerCase().includes(searchClient.toLowerCase())))
                    .map(asso => {
                    const campagnes = asso.campagnes || {};
                    const campagneTypes = Object.keys(campagnes);
                    
                    return (
                      <div key={asso.id} style={{ background: 'rgba(255,255,255,0.03)', borderRadius: '16px', padding: '24px', border: '1px solid rgba(255,255,255,0.06)' }}>
                        {/* Header client */}
                        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-start', marginBottom: '20px' }}>
                          <div>
                            <h3 style={{ fontSize: '18px', fontWeight: '600', margin: '0 0 8px', color: '#fff' }}>{asso.nom}</h3>
                            <div style={{ display: 'flex', gap: '8px', flexWrap: 'wrap' }}>
                              <span style={{ background: 'rgba(0,217,255,0.15)', color: '#00d9ff', padding: '4px 10px', borderRadius: '6px', fontSize: '11px', fontWeight: '500' }}>{asso.secteur}</span>
                              <span style={{ background: 'rgba(255,255,255,0.08)', color: 'rgba(255,255,255,0.5)', padding: '4px 10px', borderRadius: '6px', fontSize: '11px' }}>
                                {campagneTypes.length} campagne{campagneTypes.length > 1 ? 's' : ''}
                              </span>
                            </div>
                          </div>
                          <div style={{ display: 'flex', alignItems: 'center', gap: '12px' }}>
                            <p style={{ color: 'rgba(255,255,255,0.3)', fontSize: '11px', margin: 0 }}>
                              Màj: {new Date(asso.lastUpdate).toLocaleDateString('fr-FR')}
                            </p>
                            <button 
                              onClick={() => { setDeleteClientId(asso.id); setDeleteClientName(asso.nom); }}
                              style={{ padding: '6px 10px', background: 'rgba(255,82,82,0.1)', border: '1px solid rgba(255,82,82,0.3)', borderRadius: '6px', color: '#ff5252', fontSize: '12px', cursor: 'pointer', display: 'flex', alignItems: 'center', gap: '4px' }}
                            >
                              🗑️
                            </button>
                          </div>
                        </div>
                        
                        {/* Campagnes du client */}
                        {campagneTypes.length > 0 ? (
                          <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(280px, 1fr))', gap: '16px' }}>
                            {Object.entries(campagnes).map(([type, data]) => {
                              const bgColor = type === 'ifi' ? 'rgba(156,39,176,0.1)' : type === 'fa' ? 'rgba(255,152,0,0.1)' : 'rgba(76,175,80,0.1)';
                              const borderColor = type === 'ifi' ? 'rgba(156,39,176,0.25)' : type === 'fa' ? 'rgba(255,152,0,0.25)' : 'rgba(76,175,80,0.25)';
                              const accentColor = type === 'ifi' ? '#ce93d8' : type === 'fa' ? '#ffb74d' : '#81c784';
                              const emoji = type === 'ifi' ? '🟣' : type === 'fa' ? '🟠' : '🟢';
                              const label = type === 'ifi' ? 'Campagne IFI' : type === 'fa' ? 'Campagne FA' : 'Collecte annuelle';
                              
                              return (
                                <div key={type} style={{ background: bgColor, borderRadius: '12px', padding: '18px', border: `1px solid ${borderColor}` }}>
                                  {(() => {
                                    // Trouver les années disponibles (ordre chronologique: ancien → récent) - SEULEMENT celles avec collecte > 0
                                    const availableYears = ['2020', '2021', '2022', '2023', '2024', '2025'].filter(y => data[`collecte${y}`] && data[`collecte${y}`] > 0);
                                    const compKey = `${asso.id}_${type}`;
                                    const lastTwo = availableYears.slice(-2);
                                    
                                    // Utiliser la sélection personnalisée ou les 2 dernières années par défaut
                                    const fromYear = evolComparison[compKey]?.from || (lastTwo.length >= 2 ? lastTwo[0] : null);
                                    const toYear = evolComparison[compKey]?.to || (lastTwo.length >= 2 ? lastTwo[1] : null);
                                    
                                    const collecteFrom = fromYear ? data[`collecte${fromYear}`] : 0;
                                    const collecteTo = toYear ? data[`collecte${toYear}`] : 0;
                                    const customEvol = collecteFrom > 0 ? ((collecteTo - collecteFrom) / collecteFrom * 100).toFixed(1) : null;
                                    
                                    return (
                                      <>
                                        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '16px', flexWrap: 'wrap', gap: '8px' }}>
                                          <p style={{ color: accentColor, fontSize: '13px', fontWeight: '600', margin: 0 }}>{emoji} {label}</p>
                                          
                                          {availableYears.length >= 2 && (
                                            <div style={{ display: 'flex', alignItems: 'center', gap: '6px', flexWrap: 'wrap' }}>
                                              <select 
                                                value={fromYear || ''}
                                                onChange={(e) => setEvolComparison({...evolComparison, [compKey]: { ...evolComparison[compKey], from: e.target.value, to: toYear }})}
                                                style={{ padding: '4px 8px', background: 'rgba(0,0,0,0.4)', border: '1px solid rgba(255,255,255,0.15)', borderRadius: '6px', color: '#fff', fontSize: '12px', cursor: 'pointer', outline: 'none' }}
                                              >
                                                {availableYears.map(y => <option key={y} value={y}>{y}</option>)}
                                              </select>
                                              <span style={{ color: 'rgba(255,255,255,0.3)', fontSize: '12px' }}>→</span>
                                              <select 
                                                value={toYear || ''}
                                                onChange={(e) => setEvolComparison({...evolComparison, [compKey]: { ...evolComparison[compKey], from: fromYear, to: e.target.value }})}
                                                style={{ padding: '4px 8px', background: 'rgba(0,0,0,0.4)', border: '1px solid rgba(255,255,255,0.15)', borderRadius: '6px', color: '#fff', fontSize: '12px', cursor: 'pointer', outline: 'none' }}
                                              >
                                                {availableYears.map(y => <option key={y} value={y}>{y}</option>)}
                                              </select>
                                              {customEvol !== null && (
                                                <span style={{ 
                                                  color: parseFloat(customEvol) >= 0 ? '#4caf50' : '#ff5252', 
                                                  fontSize: '16px', 
                                                  fontWeight: '700',
                                                  marginLeft: '6px'
                                                }}>
                                                  {parseFloat(customEvol) >= 0 ? '+' : ''}{customEvol}%
                                                </span>
                                              )}
                                            </div>
                                          )}
                                        </div>
                                        
                                        <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(90px, 1fr))', gap: '8px' }}>
                                          {availableYears.map(year => {
                                            const collecte = data[`collecte${year}`];
                                            const dons = data[`dons${year}`];
                                            const isLatest = year === availableYears[availableYears.length - 1];
                                            const isSelected = year === fromYear || year === toYear;
                                            return (
                                              <div key={year} style={{ background: isSelected ? 'rgba(0,217,255,0.15)' : 'rgba(0,0,0,0.25)', borderRadius: '8px', padding: '10px', border: isSelected ? '1px solid rgba(0,217,255,0.3)' : '1px solid transparent', transition: 'all 0.2s' }}>
                                                <p style={{ color: isSelected ? '#00d9ff' : 'rgba(255,255,255,0.4)', fontSize: '10px', margin: '0 0 4px', textTransform: 'uppercase', fontWeight: isSelected ? '600' : '400' }}>{year}</p>
                                                <p style={{ color: isLatest ? '#4caf50' : '#fff', fontSize: '13px', fontWeight: '600', margin: '0 0 2px' }}>{formatMontant(collecte)}</p>
                                                {dons > 0 && <p style={{ color: 'rgba(255,255,255,0.4)', fontSize: '10px', margin: 0 }}>{formatNumber(dons)} dons</p>}
                                              </div>
                                            );
                                          })}
                                        </div>
                                      </>
                                    );
                                  })()}
                                </div>
                              );
                            })}
                          </div>
                        ) : (
                          <p style={{ color: 'rgba(255,255,255,0.3)', fontSize: '13px', fontStyle: 'italic', margin: 0 }}>Aucune donnée de campagne</p>
                        )}
                      </div>
                    );
                  })}
                </div>
              )}

              {/* POPUP CONFIRMATION SUPPRESSION CLIENT */}
              {deleteClientId && (
                <div style={{ position: 'fixed', top: 0, left: 0, right: 0, bottom: 0, background: 'rgba(0,0,0,0.8)', display: 'flex', alignItems: 'center', justifyContent: 'center', zIndex: 9999 }}>
                  <div style={{ background: '#1a1a2e', borderRadius: '20px', padding: '32px', maxWidth: '450px', width: '90%', border: '1px solid rgba(255,82,82,0.3)' }}>
                    <div style={{ textAlign: 'center', marginBottom: '24px' }}>
                      <div style={{ fontSize: '48px', marginBottom: '16px' }}>⚠️</div>
                      <h3 style={{ color: '#fff', fontSize: '20px', margin: '0 0 8px' }}>Supprimer ce client ?</h3>
                      <p style={{ color: '#ff5252', fontSize: '16px', fontWeight: '600', margin: '0 0 8px' }}>{deleteClientName}</p>
                      <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '14px', margin: 0 }}>Cette action est irréversible. Toutes les données de ce client seront supprimées de Firebase.</p>
                    </div>
                    <div style={{ display: 'flex', gap: '12px' }}>
                      <button 
                        onClick={() => { setDeleteClientId(null); setDeleteClientName(''); }} 
                        style={{ flex: 1, padding: '14px', background: 'rgba(255,255,255,0.1)', border: 'none', borderRadius: '10px', color: '#fff', fontSize: '14px', cursor: 'pointer' }}
                      >
                        Annuler
                      </button>
                      <button 
                        onClick={async () => {
                          try {
                            await deleteDoc(doc(db, 'associations_data', deleteClientId));
                            showSuccessModal('Client supprimé', 'Le client a été supprimé avec succès');
                            setDeleteClientId(null);
                            setDeleteClientName('');
                          } catch (error) {
                            console.error('Erreur suppression:', error);
                            showErrorModal('Erreur', 'Erreur lors de la suppression');
                          }
                        }}
                        style={{ flex: 1, padding: '14px', background: '#ff5252', border: 'none', borderRadius: '10px', color: '#fff', fontSize: '14px', fontWeight: '600', cursor: 'pointer' }}
                      >
                        🗑️ Supprimer
                      </button>
                    </div>
                  </div>
                </div>
              )}
            </>
          )}

          {activeTab === 'graphiques' && (
            <>
              {/* ÉTAPE 1 : Choix du type de campagne */}
              {dashboardStep === 1 && (
                <div style={{ textAlign: 'center', padding: '40px 20px' }}>
                  <h1 style={{ fontSize: '32px', fontWeight: '700', marginBottom: '12px', background: 'linear-gradient(135deg, #00d9ff, #0099ff)', WebkitBackgroundClip: 'text', WebkitTextFillColor: 'transparent' }}>📊 Tableau de bord</h1>
                  <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '16px', marginBottom: '48px' }}>Quelle campagne souhaitez-vous analyser ?</p>
                  
                  <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(280px, 1fr))', gap: '24px', maxWidth: '1000px', margin: '0 auto' }}>
                    {/* Bloc FA */}
                    <button 
                      onClick={() => { setGraphFilterType('fin_annee'); setDashboardStep(2); }}
                      style={{ 
                        background: 'linear-gradient(135deg, rgba(255,152,0,0.15) 0%, rgba(255,193,7,0.1) 100%)', 
                        border: '2px solid rgba(255,152,0,0.3)', 
                        borderRadius: '20px', 
                        padding: '40px 30px', 
                        cursor: 'pointer',
                        transition: 'all 0.3s ease',
                        textAlign: 'center'
                      }}
                      onMouseOver={(e) => { e.currentTarget.style.transform = 'translateY(-8px)'; e.currentTarget.style.boxShadow = '0 20px 40px rgba(255,152,0,0.2)'; e.currentTarget.style.borderColor = 'rgba(255,152,0,0.6)'; }}
                      onMouseOut={(e) => { e.currentTarget.style.transform = 'translateY(0)'; e.currentTarget.style.boxShadow = 'none'; e.currentTarget.style.borderColor = 'rgba(255,152,0,0.3)'; }}
                    >
                      <div style={{ fontSize: '48px', marginBottom: '16px' }}>🎄</div>
                      <h3 style={{ color: '#ffb74d', fontSize: '22px', fontWeight: '700', margin: '0 0 8px' }}>Fin d'année</h3>
                      <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '14px', margin: 0 }}>Campagne FA</p>
                    </button>
                    
                    {/* Bloc IFI */}
                    <button 
                      onClick={() => { setGraphFilterType('ifi'); setDashboardStep(2); }}
                      style={{ 
                        background: 'linear-gradient(135deg, rgba(156,39,176,0.15) 0%, rgba(103,58,183,0.1) 100%)', 
                        border: '2px solid rgba(156,39,176,0.3)', 
                        borderRadius: '20px', 
                        padding: '40px 30px', 
                        cursor: 'pointer',
                        transition: 'all 0.3s ease',
                        textAlign: 'center'
                      }}
                      onMouseOver={(e) => { e.currentTarget.style.transform = 'translateY(-8px)'; e.currentTarget.style.boxShadow = '0 20px 40px rgba(156,39,176,0.2)'; e.currentTarget.style.borderColor = 'rgba(156,39,176,0.6)'; }}
                      onMouseOut={(e) => { e.currentTarget.style.transform = 'translateY(0)'; e.currentTarget.style.boxShadow = 'none'; e.currentTarget.style.borderColor = 'rgba(156,39,176,0.3)'; }}
                    >
                      <div style={{ fontSize: '48px', marginBottom: '16px' }}>💎</div>
                      <h3 style={{ color: '#ce93d8', fontSize: '22px', fontWeight: '700', margin: '0 0 8px' }}>IFI</h3>
                      <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '14px', margin: 0 }}>Campagne IFI</p>
                    </button>
                    
                    {/* Bloc Annuelle */}
                    <button 
                      onClick={() => { setGraphFilterType('annuelle'); setDashboardStep(2); }}
                      style={{ 
                        background: 'linear-gradient(135deg, rgba(76,175,80,0.15) 0%, rgba(129,199,132,0.1) 100%)', 
                        border: '2px solid rgba(76,175,80,0.3)', 
                        borderRadius: '20px', 
                        padding: '40px 30px', 
                        cursor: 'pointer',
                        transition: 'all 0.3s ease',
                        textAlign: 'center'
                      }}
                      onMouseOver={(e) => { e.currentTarget.style.transform = 'translateY(-8px)'; e.currentTarget.style.boxShadow = '0 20px 40px rgba(76,175,80,0.2)'; e.currentTarget.style.borderColor = 'rgba(76,175,80,0.6)'; }}
                      onMouseOut={(e) => { e.currentTarget.style.transform = 'translateY(0)'; e.currentTarget.style.boxShadow = 'none'; e.currentTarget.style.borderColor = 'rgba(76,175,80,0.3)'; }}
                    >
                      <div style={{ fontSize: '48px', marginBottom: '16px' }}>📅</div>
                      <h3 style={{ color: '#81c784', fontSize: '22px', fontWeight: '700', margin: '0 0 8px' }}>Annuelle</h3>
                      <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '14px', margin: 0 }}>Collecte annuelle</p>
                    </button>
                  </div>
                </div>
              )}

              {/* ÉTAPE 2 : Choix de la segmentation */}
              {dashboardStep === 2 && (
                <div style={{ textAlign: 'center', padding: '40px 20px' }}>
                  <button 
                    onClick={() => setDashboardStep(1)}
                    style={{ background: 'rgba(255,255,255,0.1)', border: 'none', borderRadius: '10px', padding: '10px 20px', color: '#fff', fontSize: '14px', cursor: 'pointer', marginBottom: '24px' }}
                  >
                    ← Retour
                  </button>
                  
                  <div style={{ marginBottom: '24px' }}>
                    <span style={{ 
                      background: graphFilterType === 'fin_annee' ? 'rgba(255,152,0,0.2)' : graphFilterType === 'ifi' ? 'rgba(156,39,176,0.2)' : 'rgba(76,175,80,0.2)',
                      color: graphFilterType === 'fin_annee' ? '#ffb74d' : graphFilterType === 'ifi' ? '#ce93d8' : '#81c784',
                      padding: '8px 16px',
                      borderRadius: '20px',
                      fontSize: '14px',
                      fontWeight: '600'
                    }}>
                      {graphFilterType === 'fin_annee' ? '🎄 Fin d\'année' : graphFilterType === 'ifi' ? '💎 IFI' : '📅 Annuelle'}
                    </span>
                  </div>
                  
                  <h2 style={{ fontSize: '28px', fontWeight: '700', marginBottom: '12px', color: '#fff' }}>Quelle segmentation ?</h2>
                  <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '16px', marginBottom: '48px' }}>Filtrer par taille de collecte</p>
                  
                  <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(250px, 1fr))', gap: '24px', maxWidth: '900px', margin: '0 auto' }}>
                    {/* Tous */}
                    <button 
                      onClick={() => { setGraphFilterMontant('all'); setDashboardStep(3); }}
                      style={{ 
                        background: 'linear-gradient(135deg, rgba(0,217,255,0.15) 0%, rgba(0,153,255,0.1) 100%)', 
                        border: '2px solid rgba(0,217,255,0.3)', 
                        borderRadius: '20px', 
                        padding: '36px 30px', 
                        cursor: 'pointer',
                        transition: 'all 0.3s ease',
                        textAlign: 'center'
                      }}
                      onMouseOver={(e) => { e.currentTarget.style.transform = 'translateY(-8px)'; e.currentTarget.style.boxShadow = '0 20px 40px rgba(0,217,255,0.2)'; e.currentTarget.style.borderColor = 'rgba(0,217,255,0.6)'; }}
                      onMouseOut={(e) => { e.currentTarget.style.transform = 'translateY(0)'; e.currentTarget.style.boxShadow = 'none'; e.currentTarget.style.borderColor = 'rgba(0,217,255,0.3)'; }}
                    >
                      <div style={{ fontSize: '40px', marginBottom: '12px' }}>👥</div>
                      <h3 style={{ color: '#00d9ff', fontSize: '20px', fontWeight: '700', margin: '0 0 8px' }}>Tous les clients</h3>
                      <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '13px', margin: 0 }}>Toutes tailles confondues</p>
                    </button>
                    
                    {/* < 1M€ */}
                    <button 
                      onClick={() => { setGraphFilterMontant('moins_1m'); setDashboardStep(3); }}
                      style={{ 
                        background: 'linear-gradient(135deg, rgba(255,193,7,0.15) 0%, rgba(255,235,59,0.1) 100%)', 
                        border: '2px solid rgba(255,193,7,0.3)', 
                        borderRadius: '20px', 
                        padding: '36px 30px', 
                        cursor: 'pointer',
                        transition: 'all 0.3s ease',
                        textAlign: 'center'
                      }}
                      onMouseOver={(e) => { e.currentTarget.style.transform = 'translateY(-8px)'; e.currentTarget.style.boxShadow = '0 20px 40px rgba(255,193,7,0.2)'; e.currentTarget.style.borderColor = 'rgba(255,193,7,0.6)'; }}
                      onMouseOut={(e) => { e.currentTarget.style.transform = 'translateY(0)'; e.currentTarget.style.boxShadow = 'none'; e.currentTarget.style.borderColor = 'rgba(255,193,7,0.3)'; }}
                    >
                      <div style={{ fontSize: '40px', marginBottom: '12px' }}>🏠</div>
                      <h3 style={{ color: '#ffc107', fontSize: '20px', fontWeight: '700', margin: '0 0 8px' }}>&lt; 1M€</h3>
                      <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '13px', margin: 0 }}>Petites et moyennes collectes</p>
                    </button>
                    
                    {/* ≥ 1M€ */}
                    <button 
                      onClick={() => { setGraphFilterMontant('plus_1m'); setDashboardStep(3); }}
                      style={{ 
                        background: 'linear-gradient(135deg, rgba(233,30,99,0.15) 0%, rgba(244,67,54,0.1) 100%)', 
                        border: '2px solid rgba(233,30,99,0.3)', 
                        borderRadius: '20px', 
                        padding: '36px 30px', 
                        cursor: 'pointer',
                        transition: 'all 0.3s ease',
                        textAlign: 'center'
                      }}
                      onMouseOver={(e) => { e.currentTarget.style.transform = 'translateY(-8px)'; e.currentTarget.style.boxShadow = '0 20px 40px rgba(233,30,99,0.2)'; e.currentTarget.style.borderColor = 'rgba(233,30,99,0.6)'; }}
                      onMouseOut={(e) => { e.currentTarget.style.transform = 'translateY(0)'; e.currentTarget.style.boxShadow = 'none'; e.currentTarget.style.borderColor = 'rgba(233,30,99,0.3)'; }}
                    >
                      <div style={{ fontSize: '40px', marginBottom: '12px' }}>🏢</div>
                      <h3 style={{ color: '#f48fb1', fontSize: '20px', fontWeight: '700', margin: '0 0 8px' }}>≥ 1M€</h3>
                      <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '13px', margin: 0 }}>Grandes collectes</p>
                    </button>
                  </div>
                </div>
              )}

              {/* ÉTAPE 3 : Dashboard */}
              {dashboardStep === 3 && (
                <>
                  <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '16px', flexWrap: 'wrap', gap: '16px' }}>
                    <button 
                      onClick={() => { setDashboardStep(1); setGraphFilterType(''); setGraphFilterMontant(''); }}
                      style={{ background: 'rgba(255,255,255,0.1)', border: 'none', borderRadius: '10px', padding: '10px 16px', color: '#fff', fontSize: '14px', cursor: 'pointer', display: 'flex', alignItems: 'center', gap: '8px' }}
                    >
                      ← Changer de campagne
                    </button>
                    <div style={{ display: 'flex', gap: '12px', flexWrap: 'wrap', alignItems: 'center' }}>
                      <span style={{ 
                        background: graphFilterType === 'fin_annee' ? 'rgba(255,152,0,0.2)' : graphFilterType === 'ifi' ? 'rgba(156,39,176,0.2)' : 'rgba(76,175,80,0.2)',
                        color: graphFilterType === 'fin_annee' ? '#ffb74d' : graphFilterType === 'ifi' ? '#ce93d8' : '#81c784',
                        padding: '8px 16px',
                        borderRadius: '20px',
                        fontSize: '13px',
                        fontWeight: '600'
                      }}>
                        {graphFilterType === 'fin_annee' ? '🎄 Fin d\'année' : graphFilterType === 'ifi' ? '💎 IFI' : '📅 Annuelle'}
                      </span>
                      <span style={{ 
                        background: 'rgba(255,255,255,0.1)',
                        color: '#fff',
                        padding: '8px 16px',
                        borderRadius: '20px',
                        fontSize: '13px',
                        fontWeight: '500'
                      }}>
                        {graphFilterMontant === 'all' ? '👥 Tous' : graphFilterMontant === 'moins_1m' ? '🏠 < 1M€' : '🏢 ≥ 1M€'}
                      </span>
                    </div>
                  </div>
                  
                  {/* Filtre secteur discret */}
                  <div style={{ marginBottom: '24px' }}>
                    <select 
                      value={filterCategorie} 
                      onChange={(e) => setFilterCategorie(e.target.value)} 
                      style={{ padding: '10px 16px', background: 'rgba(255,255,255,0.05)', border: '1px solid rgba(255,255,255,0.1)', borderRadius: '8px', color: '#fff', fontSize: '13px', cursor: 'pointer', minWidth: '180px' }}
                    >
                      <option value="all">🏷️ Tous secteurs</option>
                      {CATEGORIES.map(cat => <option key={cat} value={cat}>{cat}</option>)}
                    </select>
                  </div>
              {(() => {
                const graphAssociations = dashboardAssociations.filter(a => {
                  if (a.typeCollecte !== graphFilterType) return false;
                  if (graphFilterMontant === 'moins_1m' && a.collecte2024 >= 1000000) return false;
                  if (graphFilterMontant === 'plus_1m' && a.collecte2024 < 1000000) return false;
                  if (filterCategorie !== 'all' && a.categorie !== filterCategorie) return false;
                  return true;
                });
                const graphTotalCollecte2024 = graphAssociations.reduce((sum, a) => sum + a.collecte2024, 0);
                const graphTotalCollecte2025 = graphAssociations.reduce((sum, a) => sum + a.collecte2025, 0);
                const graphTotalDons2024 = graphAssociations.reduce((sum, a) => sum + a.dons2024, 0);
                const graphTotalDons2025 = graphAssociations.reduce((sum, a) => sum + a.dons2025, 0);
                
                const evolMarcheCollecte = graphTotalCollecte2024 > 0 ? ((graphTotalCollecte2025 - graphTotalCollecte2024) / graphTotalCollecte2024 * 100) : 0;
                const evolMarcheDons = graphTotalDons2024 > 0 ? ((graphTotalDons2025 - graphTotalDons2024) / graphTotalDons2024 * 100) : 0;
                
                const moyEvolCollecte = graphAssociations.length > 0 ? graphAssociations.reduce((sum, a) => sum + (a.collecte2024 > 0 ? ((a.collecte2025 - a.collecte2024) / a.collecte2024 * 100) : 0), 0) / graphAssociations.length : 0;
                const moyEvolDons = graphAssociations.length > 0 ? graphAssociations.reduce((sum, a) => sum + (a.dons2024 > 0 ? ((a.dons2025 - a.dons2024) / a.dons2024 * 100) : 0), 0) / graphAssociations.length : 0;
                
                const evolDmMarche = (() => {
                  const dm2024 = graphTotalDons2024 > 0 ? graphTotalCollecte2024 / graphTotalDons2024 : 0;
                  const dm2025 = graphTotalDons2025 > 0 ? graphTotalCollecte2025 / graphTotalDons2025 : 0;
                  return dm2024 > 0 ? ((dm2025 - dm2024) / dm2024 * 100) : 0;
                })();
                const moyEvolDm = (() => {
                  const evols = graphAssociations.filter(a => a.dons2024 > 0 && a.dons2025 > 0).map(a => {
                    const dm2024 = a.collecte2024 / a.dons2024;
                    const dm2025 = a.collecte2025 / a.dons2025;
                    return dm2024 > 0 ? ((dm2025 - dm2024) / dm2024 * 100) : 0;
                  });
                  return evols.length > 0 ? evols.reduce((s, e) => s + e, 0) / evols.length : 0;
                })();
                
                const graphStatsByCategorie = CATEGORIES.map(cat => {
                  const assocs = graphAssociations.filter(a => a.categorie === cat);
                  return { categorie: cat, count: assocs.length, collecte2024: assocs.reduce((sum, a) => sum + a.collecte2024, 0), collecte2025: assocs.reduce((sum, a) => sum + a.collecte2025, 0) };
                }).filter(s => s.count > 0);
                return (
                  <>
                    <div style={{ marginBottom: '24px' }}><span style={{ background: 'rgba(0,217,255,0.15)', color: '#00d9ff', padding: '8px 16px', borderRadius: '20px', fontSize: '14px', fontWeight: '500' }}>{graphAssociations.length} client{graphAssociations.length > 1 ? 's' : ''} sélectionné{graphAssociations.length > 1 ? 's' : ''}</span></div>
                    <div style={{ background: 'linear-gradient(135deg, rgba(0,217,255,0.1) 0%, rgba(0,153,255,0.05) 100%)', borderRadius: '16px', padding: '28px', border: '1px solid rgba(0,217,255,0.2)', marginBottom: '24px' }}>
                      <h3 style={{ fontSize: '16px', marginBottom: '24px', color: '#00d9ff' }}>🌍 Vision globale</h3>
                      <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(140px, 1fr))', gap: '24px' }}>
                        <div style={{ background: 'rgba(0,0,0,0.2)', borderRadius: '12px', padding: '20px' }}>
                          <p style={{ color: 'rgba(255,255,255,0.7)', fontSize: '14px', fontWeight: '600', margin: '0 0 16px', textAlign: 'center' }}>📊 Évolution collecte</p>
                          <div style={{ background: 'rgba(0,217,255,0.1)', borderRadius: '8px', padding: '12px', marginBottom: '8px' }}>
                            <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '11px', margin: '0 0 4px' }}>Marché global</p>
                            <p style={{ color: evolMarcheCollecte >= 0 ? '#4caf50' : '#ff5252', fontSize: '22px', fontWeight: '700', margin: 0 }}>{evolMarcheCollecte >= 0 ? '+' : ''}{evolMarcheCollecte.toFixed(1)}%</p>
                          </div>
                          <div style={{ background: 'rgba(255,255,255,0.05)', borderRadius: '8px', padding: '12px' }}>
                            <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '11px', margin: '0 0 4px' }}>Moyenne des assos</p>
                            <p style={{ color: moyEvolCollecte >= 0 ? '#4caf50' : '#ff5252', fontSize: '22px', fontWeight: '700', margin: 0 }}>{moyEvolCollecte >= 0 ? '+' : ''}{moyEvolCollecte.toFixed(1)}%</p>
                          </div>
                        </div>
                        <div style={{ background: 'rgba(0,0,0,0.2)', borderRadius: '12px', padding: '20px' }}>
                          <p style={{ color: 'rgba(255,255,255,0.7)', fontSize: '14px', fontWeight: '600', margin: '0 0 16px', textAlign: 'center' }}>📈 Évolution dons</p>
                          <div style={{ background: 'rgba(0,217,255,0.1)', borderRadius: '8px', padding: '12px', marginBottom: '8px' }}>
                            <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '11px', margin: '0 0 4px' }}>Marché global</p>
                            <p style={{ color: evolMarcheDons >= 0 ? '#4caf50' : '#ff5252', fontSize: '22px', fontWeight: '700', margin: 0 }}>{evolMarcheDons >= 0 ? '+' : ''}{evolMarcheDons.toFixed(1)}%</p>
                          </div>
                          <div style={{ background: 'rgba(255,255,255,0.05)', borderRadius: '8px', padding: '12px' }}>
                            <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '11px', margin: '0 0 4px' }}>Moyenne des assos</p>
                            <p style={{ color: moyEvolDons >= 0 ? '#4caf50' : '#ff5252', fontSize: '22px', fontWeight: '700', margin: 0 }}>{moyEvolDons >= 0 ? '+' : ''}{moyEvolDons.toFixed(1)}%</p>
                          </div>
                        </div>
                        <div style={{ background: 'rgba(0,0,0,0.2)', borderRadius: '12px', padding: '20px' }}>
                          <p style={{ color: 'rgba(255,255,255,0.7)', fontSize: '14px', fontWeight: '600', margin: '0 0 16px', textAlign: 'center' }}>💰 Évolution don moyen</p>
                          <div style={{ background: 'rgba(0,217,255,0.1)', borderRadius: '8px', padding: '12px', marginBottom: '8px' }}>
                            <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '11px', margin: '0 0 4px' }}>Marché global</p>
                            <p style={{ color: evolDmMarche >= 0 ? '#4caf50' : '#ff5252', fontSize: '22px', fontWeight: '700', margin: 0 }}>{evolDmMarche >= 0 ? '+' : ''}{evolDmMarche.toFixed(1)}%</p>
                          </div>
                          <div style={{ background: 'rgba(255,255,255,0.05)', borderRadius: '8px', padding: '12px' }}>
                            <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '11px', margin: '0 0 4px' }}>Moyenne des assos</p>
                            <p style={{ color: moyEvolDm >= 0 ? '#4caf50' : '#ff5252', fontSize: '22px', fontWeight: '700', margin: 0 }}>{moyEvolDm >= 0 ? '+' : ''}{moyEvolDm.toFixed(1)}%</p>
                          </div>
                        </div>
                      </div>
                      <p style={{ color: 'rgba(255,255,255,0.4)', fontSize: '11px', margin: '16px 0 0', fontStyle: 'italic', textAlign: 'center' }}>💡 Marché global = pondéré par la taille • Moyenne des assos = chaque asso compte pareil</p>
                    </div>
                    
                    {/* MIN / MAX ÉVOLUTION */}
                    {(() => {
                      const evolutions = graphAssociations.map(a => ({
                        evol: a.collecte2024 > 0 ? ((a.collecte2025 - a.collecte2024) / a.collecte2024 * 100) : 0
                      }));
                      const sorted = [...evolutions].sort((a, b) => a.evol - b.evol);
                      const minEvol = sorted.length > 0 ? sorted[0].evol : 0;
                      const maxEvol = sorted.length > 0 ? sorted[sorted.length - 1].evol : 0;
                      return (
                        <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(250px, 1fr))', gap: '16px', marginBottom: '24px' }}>
                          <div style={{ background: 'linear-gradient(135deg, rgba(76,175,80,0.15) 0%, rgba(102,187,106,0.1) 100%)', borderRadius: '16px', padding: '20px', border: '1px solid rgba(76,175,80,0.3)' }}>
                            <div style={{ display: 'flex', alignItems: 'center', gap: '12px', marginBottom: '12px' }}>
                              <span style={{ fontSize: '32px' }}>🚀</span>
                              <div>
                                <p style={{ color: 'rgba(255,255,255,0.6)', fontSize: '12px', margin: '0 0 4px' }}>Meilleure évolution</p>
                                <p style={{ color: '#4caf50', fontSize: '28px', fontWeight: '700', margin: 0 }}>+{maxEvol.toFixed(1)}%</p>
                              </div>
                            </div>
                            <p style={{ color: 'rgba(255,255,255,0.4)', fontSize: '11px', margin: 0, fontStyle: 'italic' }}>La plus forte progression parmi les {graphAssociations.length} clients</p>
                          </div>
                          <div style={{ background: 'linear-gradient(135deg, rgba(255,82,82,0.15) 0%, rgba(255,123,123,0.1) 100%)', borderRadius: '16px', padding: '20px', border: '1px solid rgba(255,82,82,0.3)' }}>
                            <div style={{ display: 'flex', alignItems: 'center', gap: '12px', marginBottom: '12px' }}>
                              <span style={{ fontSize: '32px' }}>📉</span>
                              <div>
                                <p style={{ color: 'rgba(255,255,255,0.6)', fontSize: '12px', margin: '0 0 4px' }}>Plus faible évolution</p>
                                <p style={{ color: minEvol >= 0 ? '#4caf50' : '#ff5252', fontSize: '28px', fontWeight: '700', margin: 0 }}>{minEvol >= 0 ? '+' : ''}{minEvol.toFixed(1)}%</p>
                              </div>
                            </div>
                            <p style={{ color: 'rgba(255,255,255,0.4)', fontSize: '11px', margin: 0, fontStyle: 'italic' }}>La plus faible progression parmi les {graphAssociations.length} clients</p>
                          </div>
                        </div>
                      );
                    })()}
                    
                    <div style={{ background: 'rgba(255,255,255,0.03)', borderRadius: '16px', padding: '28px', border: '1px solid rgba(255,255,255,0.06)' }}>
                      <h3 style={{ fontSize: '16px', marginBottom: '24px' }}>📈 Progression par secteur</h3>
                      {graphStatsByCategorie.length === 0 ? <p style={{ color: 'rgba(255,255,255,0.5)', textAlign: 'center', padding: '40px' }}>Aucune donnée pour ces critères</p> : graphStatsByCategorie.map(stat => ({ ...stat, evolution: stat.collecte2024 > 0 ? ((stat.collecte2025 - stat.collecte2024) / stat.collecte2024 * 100) : 0 })).sort((a, b) => b.evolution - a.evolution).map((stat, i) => {
                        const maxEvol = Math.max(...graphStatsByCategorie.map(s => Math.abs(s.collecte2024 > 0 ? ((s.collecte2025 - s.collecte2024) / s.collecte2024 * 100) : 0)), 1);
                        return (
                          <div key={i} style={{ marginBottom: '24px' }}>
                            <div style={{ display: 'flex', justifyContent: 'space-between', marginBottom: '10px' }}><span style={{ fontSize: '15px' }}>{stat.categorie}</span><span style={{ color: stat.evolution >= 0 ? '#4caf50' : '#ff5252', fontSize: '18px', fontWeight: '700' }}>{stat.evolution >= 0 ? '+' : ''}{stat.evolution.toFixed(1)}%</span></div>
                            <div style={{ background: 'rgba(255,255,255,0.05)', borderRadius: '8px', height: '32px', overflow: 'hidden' }}>
                              <div style={{ height: '100%', width: Math.min(Math.abs(stat.evolution) / maxEvol * 100, 100) + '%', background: stat.evolution >= 0 ? 'linear-gradient(90deg, #4caf50, #66bb6a)' : 'linear-gradient(90deg, #ff5252, #ff7b7b)', borderRadius: '8px', minWidth: '20px' }}></div>
                            </div>
                          </div>
                        );
                      })}
                    </div>
                    
                    {/* TOP 5 ANIMÉ */}
                    <div style={{ background: 'linear-gradient(135deg, rgba(255,215,0,0.1) 0%, rgba(255,152,0,0.05) 100%)', borderRadius: '16px', padding: '24px', border: '1px solid rgba(255,215,0,0.2)' }}>
                      <h3 style={{ fontSize: '16px', marginBottom: '20px', color: '#ffd700' }}>🏆 Top 5 meilleures progressions</h3>
                      {(() => {
                        const top5 = [...graphAssociations]
                          .map(a => ({ ...a, evol: a.collecte2024 > 0 ? ((a.collecte2025 - a.collecte2024) / a.collecte2024 * 100) : 0 }))
                          .sort((a, b) => b.evol - a.evol)
                          .slice(0, 5);
                        const maxEvol = top5.length > 0 ? Math.max(...top5.map(a => a.evol), 1) : 1;
                        const medals = ['🥇', '🥈', '🥉', '4️⃣', '5️⃣'];
                        
                        return (
                          <div style={{ display: 'flex', flexDirection: 'column', gap: '12px' }}>
                            {top5.map((assoc, i) => (
                              <div key={assoc.id} style={{ 
                                display: 'flex', 
                                alignItems: 'center', 
                                gap: '12px',
                                background: i === 0 ? 'rgba(255,215,0,0.15)' : 'rgba(255,255,255,0.03)',
                                borderRadius: '12px',
                                padding: '12px 16px',
                                border: i === 0 ? '1px solid rgba(255,215,0,0.3)' : '1px solid rgba(255,255,255,0.06)',
                                animation: `slideIn 0.5s ease ${i * 0.1}s both`
                              }}>
                                <span style={{ fontSize: '28px' }}>{medals[i]}</span>
                                <div style={{ flex: 1, minWidth: 0 }}>
                                  <p style={{ fontSize: '14px', fontWeight: '600', margin: '0 0 4px', whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis' }}>{assoc.nom}</p>
                                  <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
                                    <div style={{ flex: 1, height: '8px', background: 'rgba(255,255,255,0.1)', borderRadius: '4px', overflow: 'hidden' }}>
                                      <div style={{ 
                                        height: '100%', 
                                        width: `${(assoc.evol / maxEvol) * 100}%`, 
                                        background: i === 0 ? 'linear-gradient(90deg, #ffd700, #ffb300)' : 'linear-gradient(90deg, #4caf50, #66bb6a)',
                                        borderRadius: '4px',
                                        transition: 'width 1s ease'
                                      }}></div>
                                    </div>
                                    <span style={{ color: i === 0 ? '#ffd700' : '#4caf50', fontSize: '16px', fontWeight: '700', minWidth: '70px', textAlign: 'right' }}>+{assoc.evol.toFixed(1)}%</span>
                                  </div>
                                </div>
                              </div>
                            ))}
                          </div>
                        );
                      })()}
                    </div>
                  </>
                );
              })()}
                </>
              )}
            </>
          )}

          {activeTab === 'comparatifs' && (
            <>
              <h2 style={{ fontSize: '24px', marginBottom: '24px' }}>Comparatifs</h2>
              <div style={{ display: 'flex', gap: '16px', marginBottom: '24px', flexWrap: 'wrap' }}>
                <div>
                  <label style={{ display: 'block', color: 'rgba(255,255,255,0.6)', fontSize: '12px', marginBottom: '6px' }}>Type de campagne</label>
                  <select value={graphFilterType} onChange={(e) => setGraphFilterType(e.target.value)} style={{ padding: '10px 16px', background: 'rgba(255,255,255,0.05)', border: '1px solid rgba(255,255,255,0.1)', borderRadius: '8px', color: '#fff', fontSize: '14px', cursor: 'pointer', minWidth: '200px' }}>
                    <option value="fin_annee">Campagne de fin d'année 25 vs 24</option>
                    <option value="ifi">Campagne IFI 25 vs 24</option>
                    <option value="annuelle">Collecte annuelle 25 vs 24</option>
                  </select>
                </div>
                <div>
                  <label style={{ display: 'block', color: 'rgba(255,255,255,0.6)', fontSize: '12px', marginBottom: '6px' }}>Segmentation par montant (2024)</label>
                  <select value={graphFilterMontant} onChange={(e) => setGraphFilterMontant(e.target.value)} style={{ padding: '10px 16px', background: 'rgba(255,255,255,0.05)', border: '1px solid rgba(255,255,255,0.1)', borderRadius: '8px', color: '#fff', fontSize: '14px', cursor: 'pointer', minWidth: '200px' }}>
                    <option value="all">Tous les clients</option>
                    <option value="moins_1m">Clients &lt; 1M€ (2024)</option>
                    <option value="plus_1m">Clients ≥ 1M€ (2024)</option>
                  </select>
                </div>
              </div>
              {(() => {
                const comparatifAssociations = dashboardAssociations.filter(a => {
                  if (a.typeCollecte !== graphFilterType) return false;
                  if (graphFilterMontant === 'moins_1m' && a.collecte2024 >= 1000000) return false;
                  if (graphFilterMontant === 'plus_1m' && a.collecte2024 < 1000000) return false;
                  if (filterCategorie !== 'all' && a.categorie !== filterCategorie) return false;
                  return true;
                });
                return (
                  <>
                    <div style={{ marginBottom: '24px' }}><span style={{ background: 'rgba(0,217,255,0.15)', color: '#00d9ff', padding: '8px 16px', borderRadius: '20px', fontSize: '14px', fontWeight: '500' }}>{comparatifAssociations.length} client{comparatifAssociations.length > 1 ? 's' : ''} sélectionné{comparatifAssociations.length > 1 ? 's' : ''}</span></div>
                    <div style={{ background: 'rgba(255,255,255,0.03)', borderRadius: '16px', padding: '24px', border: '1px solid rgba(255,255,255,0.06)', marginBottom: '24px' }}>
                      <h3 style={{ fontSize: '16px', marginBottom: '20px' }}>🏆 Top associations par collecte 2025</h3>
                      {[...comparatifAssociations].sort((a, b) => b.collecte2025 - a.collecte2025).slice(0, 5).map((assoc, i) => (
                        <div key={assoc.id} style={{ display: 'flex', alignItems: 'center', gap: '16px', padding: '12px 0', borderBottom: i < 4 ? '1px solid rgba(255,255,255,0.06)' : 'none' }}>
                          <span style={{ width: '32px', height: '32px', background: i === 0 ? 'linear-gradient(135deg, #ffd700, #ffb300)' : 'rgba(255,255,255,0.1)', borderRadius: '8px', display: 'flex', alignItems: 'center', justifyContent: 'center', fontSize: '14px', fontWeight: '700', color: i === 0 ? '#000' : '#fff' }}>{i + 1}</span>
                          <div style={{ flex: 1 }}><p style={{ fontSize: '15px', fontWeight: '500', margin: 0 }}>{assoc.nom}</p><p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '12px', margin: 0 }}>{assoc.categorie}</p></div>
                          <span style={{ color: '#00d9ff', fontSize: '18px', fontWeight: '700' }}>{formatMontant(assoc.collecte2025)}</span>
                        </div>
                      ))}
                    </div>
                    <div style={{ background: 'rgba(255,255,255,0.03)', borderRadius: '16px', padding: '24px', border: '1px solid rgba(255,255,255,0.06)' }}>
                      <h3 style={{ fontSize: '16px', marginBottom: '20px' }}>📈 Meilleures progressions</h3>
                      {[...comparatifAssociations].sort((a, b) => parseFloat(calcEvolution(b.collecte2024, b.collecte2025)) - parseFloat(calcEvolution(a.collecte2024, a.collecte2025))).slice(0, 5).map((assoc, i) => (
                        <div key={assoc.id} style={{ display: 'flex', alignItems: 'center', gap: '16px', padding: '12px 0', borderBottom: i < 4 ? '1px solid rgba(255,255,255,0.06)' : 'none' }}>
                          <span style={{ width: '32px', height: '32px', background: 'rgba(76,175,80,0.2)', borderRadius: '8px', display: 'flex', alignItems: 'center', justifyContent: 'center', fontSize: '14px', fontWeight: '700', color: '#4caf50' }}>{i + 1}</span>
                          <div style={{ flex: 1 }}><p style={{ fontSize: '15px', fontWeight: '500', margin: 0 }}>{assoc.nom}</p><p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '12px', margin: 0 }}>{assoc.categorie}</p></div>
                          <span style={{ color: '#4caf50', fontSize: '18px', fontWeight: '700' }}>+{calcEvolution(assoc.collecte2024, assoc.collecte2025)}%</span>
                        </div>
                      ))}
                    </div>
                  </>
                );
              })()}
            </>
          )}

          {activeTab === 'benchmark' && (
            <>
              {/* ÉTAPE 1 : Choix du client */}
              {benchmarkStep === 1 && (
                <div style={{ textAlign: 'center', padding: '40px 20px' }}>
                  <h1 style={{ fontSize: '32px', fontWeight: '700', marginBottom: '12px', background: 'linear-gradient(135deg, #ff9800, #ffc107)', WebkitBackgroundClip: 'text', WebkitTextFillColor: 'transparent' }}>🎯 Positionnement marché</h1>
                  <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '16px', marginBottom: '48px' }}>Sélectionnez le client à positionner par rapport au marché</p>
                  
                  <div style={{ maxWidth: '600px', margin: '0 auto' }}>
                    <div style={{ background: 'rgba(255,255,255,0.03)', borderRadius: '20px', padding: '32px', border: '1px solid rgba(255,255,255,0.06)' }}>
                      <label style={{ display: 'block', color: 'rgba(255,255,255,0.6)', fontSize: '14px', marginBottom: '12px', textAlign: 'left' }}>🏢 Client</label>
                      <select 
                        value={benchmarkAssocId} 
                        onChange={(e) => setBenchmarkAssocId(e.target.value)} 
                        style={{ width: '100%', padding: '16px 20px', background: 'rgba(255,255,255,0.05)', border: '2px solid rgba(255,152,0,0.3)', borderRadius: '12px', color: '#fff', fontSize: '16px', cursor: 'pointer', marginBottom: '24px' }}
                      >
                        <option value="">-- Sélectionner un client --</option>
                        {firebaseAssociations.map(a => <option key={a.id} value={a.id}>{a.nom}</option>)}
                      </select>
                      
                      <button 
                        onClick={() => { if (benchmarkAssocId) setBenchmarkStep(2); }}
                        disabled={!benchmarkAssocId}
                        style={{ 
                          width: '100%', 
                          padding: '16px', 
                          background: benchmarkAssocId ? 'linear-gradient(135deg, #ff9800, #ffc107)' : 'rgba(255,255,255,0.1)', 
                          border: 'none', 
                          borderRadius: '12px', 
                          color: '#fff', 
                          fontSize: '16px', 
                          fontWeight: '600', 
                          cursor: benchmarkAssocId ? 'pointer' : 'not-allowed',
                          display: 'flex',
                          alignItems: 'center',
                          justifyContent: 'center',
                          gap: '10px'
                        }}
                      >
                        Continuer →
                      </button>
                    </div>
                    
                    {/* Aperçu du client sélectionné */}
                    {benchmarkAssocId && (() => {
                      const client = firebaseAssociations.find(a => a.id === benchmarkAssocId);
                      if (!client) return null;
                      return (
                        <div style={{ marginTop: '24px', background: 'rgba(255,152,0,0.05)', borderRadius: '16px', padding: '20px', border: '1px solid rgba(255,152,0,0.15)', textAlign: 'left' }}>
                          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '12px' }}>
                            <h4 style={{ color: '#ffb74d', fontSize: '16px', margin: 0 }}>🏢 {client.nom}</h4>
                            <span style={{ background: 'rgba(255,255,255,0.1)', padding: '4px 10px', borderRadius: '6px', fontSize: '12px', color: 'rgba(255,255,255,0.6)' }}>{client.secteur}</span>
                          </div>
                          <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '13px', margin: '0 0 12px' }}>Campagnes disponibles :</p>
                          <div style={{ display: 'flex', gap: '8px', flexWrap: 'wrap' }}>
                            {client.campagnes?.fa && <span style={{ background: 'rgba(255,152,0,0.2)', color: '#ffb74d', padding: '6px 12px', borderRadius: '8px', fontSize: '12px', fontWeight: '500' }}>🎄 FA</span>}
                            {client.campagnes?.ifi && <span style={{ background: 'rgba(156,39,176,0.2)', color: '#ce93d8', padding: '6px 12px', borderRadius: '8px', fontSize: '12px', fontWeight: '500' }}>💎 IFI</span>}
                            {client.campagnes?.annuelle && <span style={{ background: 'rgba(76,175,80,0.2)', color: '#81c784', padding: '6px 12px', borderRadius: '8px', fontSize: '12px', fontWeight: '500' }}>📅 Annuelle</span>}
                            {!client.campagnes?.fa && !client.campagnes?.ifi && !client.campagnes?.annuelle && <span style={{ color: 'rgba(255,255,255,0.4)', fontSize: '12px' }}>Aucune campagne renseignée</span>}
                          </div>
                        </div>
                      );
                    })()}
                  </div>
                </div>
              )}

              {/* ÉTAPE 2 : Choix de la campagne */}
              {benchmarkStep === 2 && (
                <div style={{ textAlign: 'center', padding: '40px 20px' }}>
                  <button 
                    onClick={() => setBenchmarkStep(1)}
                    style={{ background: 'rgba(255,255,255,0.1)', border: 'none', borderRadius: '10px', padding: '10px 20px', color: '#fff', fontSize: '14px', cursor: 'pointer', marginBottom: '24px' }}
                  >
                    ← Retour
                  </button>
                  
                  <h1 style={{ fontSize: '28px', fontWeight: '700', marginBottom: '8px', color: '#fff' }}>
                    Positionnement de <span style={{ color: '#ffb74d' }}>{firebaseAssociations.find(a => a.id === benchmarkAssocId)?.nom}</span>
                  </h1>
                  <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '16px', marginBottom: '48px' }}>Quelle campagne souhaitez-vous analyser ?</p>
                  
                  <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(280px, 1fr))', gap: '24px', maxWidth: '1000px', margin: '0 auto' }}>
                    {/* FA */}
                    {(() => {
                      const client = firebaseAssociations.find(a => a.id === benchmarkAssocId);
                      const hasFA = client?.campagnes?.fa && (client.campagnes.fa.collecte2024 || client.campagnes.fa.collecte2025);
                      return (
                        <div 
                          onClick={() => { if (hasFA) { setBenchmarkType('fin_annee'); setBenchmarkStep(3); } }}
                          style={{ 
                            background: hasFA ? 'linear-gradient(135deg, rgba(255,152,0,0.15) 0%, rgba(255,193,7,0.1) 100%)' : 'rgba(255,255,255,0.02)',
                            borderRadius: '20px', 
                            padding: '40px 32px', 
                            border: hasFA ? '2px solid rgba(255,152,0,0.3)' : '2px solid rgba(255,255,255,0.1)',
                            cursor: hasFA ? 'pointer' : 'not-allowed',
                            transition: 'all 0.3s',
                            opacity: hasFA ? 1 : 0.5
                          }}
                          onMouseOver={(e) => { if (hasFA) { e.currentTarget.style.transform = 'translateY(-8px)'; e.currentTarget.style.boxShadow = '0 20px 40px rgba(255,152,0,0.2)'; } }}
                          onMouseOut={(e) => { e.currentTarget.style.transform = 'translateY(0)'; e.currentTarget.style.boxShadow = 'none'; }}
                        >
                          <div style={{ fontSize: '56px', marginBottom: '20px' }}>🎄</div>
                          <h3 style={{ fontSize: '22px', fontWeight: '700', color: hasFA ? '#ffb74d' : 'rgba(255,255,255,0.3)', marginBottom: '8px' }}>Fin d'année</h3>
                          <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '14px', margin: 0 }}>
                            {hasFA ? 'Campagne FA disponible' : 'Pas de données FA'}
                          </p>
                        </div>
                      );
                    })()}
                    
                    {/* IFI */}
                    {(() => {
                      const client = firebaseAssociations.find(a => a.id === benchmarkAssocId);
                      const hasIFI = client?.campagnes?.ifi && (client.campagnes.ifi.collecte2024 || client.campagnes.ifi.collecte2025);
                      return (
                        <div 
                          onClick={() => { if (hasIFI) { setBenchmarkType('ifi'); setBenchmarkStep(3); } }}
                          style={{ 
                            background: hasIFI ? 'linear-gradient(135deg, rgba(156,39,176,0.15) 0%, rgba(103,58,183,0.1) 100%)' : 'rgba(255,255,255,0.02)',
                            borderRadius: '20px', 
                            padding: '40px 32px', 
                            border: hasIFI ? '2px solid rgba(156,39,176,0.3)' : '2px solid rgba(255,255,255,0.1)',
                            cursor: hasIFI ? 'pointer' : 'not-allowed',
                            transition: 'all 0.3s',
                            opacity: hasIFI ? 1 : 0.5
                          }}
                          onMouseOver={(e) => { if (hasIFI) { e.currentTarget.style.transform = 'translateY(-8px)'; e.currentTarget.style.boxShadow = '0 20px 40px rgba(156,39,176,0.2)'; } }}
                          onMouseOut={(e) => { e.currentTarget.style.transform = 'translateY(0)'; e.currentTarget.style.boxShadow = 'none'; }}
                        >
                          <div style={{ fontSize: '56px', marginBottom: '20px' }}>💎</div>
                          <h3 style={{ fontSize: '22px', fontWeight: '700', color: hasIFI ? '#ce93d8' : 'rgba(255,255,255,0.3)', marginBottom: '8px' }}>IFI</h3>
                          <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '14px', margin: 0 }}>
                            {hasIFI ? 'Campagne IFI disponible' : 'Pas de données IFI'}
                          </p>
                        </div>
                      );
                    })()}
                    
                    {/* Annuelle */}
                    {(() => {
                      const client = firebaseAssociations.find(a => a.id === benchmarkAssocId);
                      const hasAnnuelle = client?.campagnes?.annuelle && (client.campagnes.annuelle.collecte2024 || client.campagnes.annuelle.collecte2025);
                      return (
                        <div 
                          onClick={() => { if (hasAnnuelle) { setBenchmarkType('annuelle'); setBenchmarkStep(3); } }}
                          style={{ 
                            background: hasAnnuelle ? 'linear-gradient(135deg, rgba(76,175,80,0.15) 0%, rgba(129,199,132,0.1) 100%)' : 'rgba(255,255,255,0.02)',
                            borderRadius: '20px', 
                            padding: '40px 32px', 
                            border: hasAnnuelle ? '2px solid rgba(76,175,80,0.3)' : '2px solid rgba(255,255,255,0.1)',
                            cursor: hasAnnuelle ? 'pointer' : 'not-allowed',
                            transition: 'all 0.3s',
                            opacity: hasAnnuelle ? 1 : 0.5
                          }}
                          onMouseOver={(e) => { if (hasAnnuelle) { e.currentTarget.style.transform = 'translateY(-8px)'; e.currentTarget.style.boxShadow = '0 20px 40px rgba(76,175,80,0.2)'; } }}
                          onMouseOut={(e) => { e.currentTarget.style.transform = 'translateY(0)'; e.currentTarget.style.boxShadow = 'none'; }}
                        >
                          <div style={{ fontSize: '56px', marginBottom: '20px' }}>📅</div>
                          <h3 style={{ fontSize: '22px', fontWeight: '700', color: hasAnnuelle ? '#81c784' : 'rgba(255,255,255,0.3)', marginBottom: '8px' }}>Annuelle</h3>
                          <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '14px', margin: 0 }}>
                            {hasAnnuelle ? 'Collecte annuelle disponible' : 'Pas de données annuelles'}
                          </p>
                        </div>
                      );
                    })()}
                  </div>
                </div>
              )}

              {/* ÉTAPE 3 : Analyse détaillée */}
              {benchmarkStep === 3 && (() => {
                const firebaseAssoc = firebaseAssociations.find(a => a.id === benchmarkAssocId);
                if (!firebaseAssoc) return null;
                
                const campagneKey = benchmarkType === 'fin_annee' ? 'fa' : benchmarkType;
                const campagneData = firebaseAssoc.campagnes?.[campagneKey];
                
                if (!campagneData || (!campagneData.collecte2024 && !campagneData.collecte2025)) {
                  return (
                    <div style={{ textAlign: 'center', padding: '40px' }}>
                      <button onClick={() => setBenchmarkStep(2)} style={{ background: 'rgba(255,255,255,0.1)', border: 'none', borderRadius: '10px', padding: '10px 20px', color: '#fff', fontSize: '14px', cursor: 'pointer', marginBottom: '24px' }}>← Retour</button>
                      <div style={{ background: 'rgba(255,152,0,0.1)', borderRadius: '16px', padding: '32px', border: '1px solid rgba(255,152,0,0.3)' }}>
                        <div style={{ fontSize: '48px', marginBottom: '16px' }}>⚠️</div>
                        <h3 style={{ color: '#ffb74d', fontSize: '18px', margin: '0 0 12px' }}>Analyse non disponible</h3>
                        <p style={{ color: 'rgba(255,255,255,0.6)', fontSize: '14px', margin: 0 }}>Pas de données pour cette campagne.</p>
                      </div>
                    </div>
                  );
                }
                
                const selectedAssoc = {
                  id: `${firebaseAssoc.id}-${campagneKey}`,
                  visibleId: firebaseAssoc.id,
                  nom: firebaseAssoc.nom,
                  categorie: firebaseAssoc.secteur,
                  typeCollecte: benchmarkType,
                  collecte2024: campagneData.collecte2024 || 0,
                  collecte2025: campagneData.collecte2025 || 0,
                  dons2024: campagneData.dons2024 || 0,
                  dons2025: campagneData.dons2025 || 0
                };
                
                const assocsSameType = dashboardAssociations.filter(a => a.typeCollecte === benchmarkType && a.visibleId !== selectedAssoc.visibleId);
                const assocsSameCategorie = assocsSameType.filter(a => a.categorie === selectedAssoc.categorie);
                
                const calcEvol = (a) => a.collecte2024 > 0 ? ((a.collecte2025 - a.collecte2024) / a.collecte2024 * 100) : 0;
                const calcEvolDonMoyen = (a) => {
                  const dm2024 = a.dons2024 > 0 ? a.collecte2024 / a.dons2024 : 0;
                  const dm2025 = a.dons2025 > 0 ? a.collecte2025 / a.dons2025 : 0;
                  return dm2024 > 0 ? ((dm2025 - dm2024) / dm2024 * 100) : 0;
                };
                
                const getMoyenne = (values) => values.length > 0 ? values.reduce((sum, v) => sum + v, 0) / values.length : 0;
                
                const getEvolMarche = (assos) => {
                  const total2024 = assos.reduce((sum, a) => sum + a.collecte2024, 0);
                  const total2025 = assos.reduce((sum, a) => sum + a.collecte2025, 0);
                  return total2024 > 0 ? ((total2025 - total2024) / total2024 * 100) : 0;
                };
                
                const getEvolDonMoyenMarche = (assos) => {
                  const totalCollecte2024 = assos.reduce((sum, a) => sum + a.collecte2024, 0);
                  const totalDons2024 = assos.reduce((sum, a) => sum + a.dons2024, 0);
                  const totalCollecte2025 = assos.reduce((sum, a) => sum + a.collecte2025, 0);
                  const totalDons2025 = assos.reduce((sum, a) => sum + a.dons2025, 0);
                  const dm2024 = totalDons2024 > 0 ? totalCollecte2024 / totalDons2024 : 0;
                  const dm2025 = totalDons2025 > 0 ? totalCollecte2025 / totalDons2025 : 0;
                  return dm2024 > 0 ? ((dm2025 - dm2024) / dm2024 * 100) : 0;
                };
                
                const getPosition = (value, moyenne) => {
                  const ecart = value - moyenne;
                  if (ecart >= 5) return 'very_above';
                  if (ecart >= 1) return 'above';
                  if (ecart > -1) return 'average';
                  if (ecart > -5) return 'below';
                  return 'very_below';
                };
                
                const getPositionText = (position) => {
                  if (position === 'very_above') return { text: 'Très au-dessus', color: '#4caf50', icon: '🚀' };
                  if (position === 'above') return { text: 'Au-dessus', color: '#8bc34a', icon: '↑' };
                  if (position === 'average') return { text: 'Dans la moyenne', color: '#ffc107', icon: '→' };
                  if (position === 'below') return { text: 'En dessous', color: '#ff9800', icon: '↓' };
                  return { text: 'Très en dessous', color: '#ff5252', icon: '⚠️' };
                };
                
                const evolCollecte = calcEvol(selectedAssoc);
                const evolDonMoyen = calcEvolDonMoyen(selectedAssoc);
                
                const evolMarcheGlobal = getEvolMarche(assocsSameType);
                const evolMarcheCat = getEvolMarche(assocsSameCategorie);
                const evolDmMarcheGlobal = getEvolDonMoyenMarche(assocsSameType);
                const evolDmMarcheCat = getEvolDonMoyenMarche(assocsSameCategorie);
                
                const moyEvolCollecteGlobal = getMoyenne(assocsSameType.map(calcEvol));
                const moyEvolDmGlobal = getMoyenne(assocsSameType.map(calcEvolDonMoyen));
                const moyEvolCollecteCat = getMoyenne(assocsSameCategorie.map(calcEvol));
                const moyEvolDmCat = getMoyenne(assocsSameCategorie.map(calcEvolDonMoyen));
                
                const renderBenchmarkCard = (title, total, subtitle, evolMarche, evolDmMarche, moyEvol, moyEvolDm) => {
                  const positionCollecte = getPosition(evolCollecte, evolMarche);
                  const positionDonMoyen = getPosition(evolDonMoyen, evolDmMarche);
                  const posCollecteText = getPositionText(positionCollecte);
                  const posDmText = getPositionText(positionDonMoyen);
                  
                  return (
                    <div style={{ background: 'rgba(255,255,255,0.03)', borderRadius: '16px', padding: '20px', border: '1px solid rgba(255,255,255,0.06)' }}>
                      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'flex-start', marginBottom: '16px' }}>
                        <div><h3 style={{ fontSize: '15px', margin: '0 0 4px', color: '#fff' }}>{title}</h3><p style={{ color: 'rgba(255,255,255,0.4)', fontSize: '12px', margin: 0 }}>{subtitle} • {total} assos</p></div>
                      </div>
                      <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '16px' }}>
                        <div style={{ background: 'rgba(0,0,0,0.2)', borderRadius: '10px', padding: '14px' }}>
                          <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '11px', margin: '0 0 6px' }}>Évol. collecte</p>
                          <div style={{ display: 'flex', alignItems: 'center', gap: '8px', marginBottom: '8px' }}>
                            <span style={{ fontSize: '24px' }}>{posCollecteText.icon}</span>
                            <span style={{ color: posCollecteText.color, fontSize: '14px', fontWeight: '600' }}>{posCollecteText.text}</span>
                          </div>
                          <p style={{ color: 'rgba(255,255,255,0.4)', fontSize: '11px', margin: '0' }}>
                            Vous : <span style={{ color: evolCollecte >= 0 ? '#4caf50' : '#ff5252' }}>{evolCollecte >= 0 ? '+' : ''}{evolCollecte.toFixed(1)}%</span> • Marché : {evolMarche >= 0 ? '+' : ''}{evolMarche.toFixed(1)}%
                          </p>
                        </div>
                        <div style={{ background: 'rgba(0,0,0,0.2)', borderRadius: '10px', padding: '14px' }}>
                          <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '11px', margin: '0 0 6px' }}>Évol. don moyen</p>
                          <div style={{ display: 'flex', alignItems: 'center', gap: '8px', marginBottom: '8px' }}>
                            <span style={{ fontSize: '24px' }}>{posDmText.icon}</span>
                            <span style={{ color: posDmText.color, fontSize: '14px', fontWeight: '600' }}>{posDmText.text}</span>
                          </div>
                          <p style={{ color: 'rgba(255,255,255,0.4)', fontSize: '11px', margin: '0' }}>
                            Vous : <span style={{ color: evolDonMoyen >= 0 ? '#4caf50' : '#ff5252' }}>{evolDonMoyen >= 0 ? '+' : ''}{evolDonMoyen.toFixed(1)}%</span> • Marché : {evolDmMarche >= 0 ? '+' : ''}{evolDmMarche.toFixed(1)}%
                          </p>
                        </div>
                      </div>
                    </div>
                  );
                };

                return (
                  <>
                    <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '24px', flexWrap: 'wrap', gap: '16px' }}>
                      <button 
                        onClick={() => setBenchmarkStep(2)}
                        style={{ background: 'rgba(255,255,255,0.1)', border: 'none', borderRadius: '10px', padding: '10px 16px', color: '#fff', fontSize: '14px', cursor: 'pointer', display: 'flex', alignItems: 'center', gap: '8px' }}
                      >
                        ← Changer de campagne
                      </button>
                      <div style={{ display: 'flex', gap: '12px', flexWrap: 'wrap', alignItems: 'center' }}>
                        <span style={{ background: 'rgba(255,152,0,0.15)', color: '#ffb74d', padding: '8px 16px', borderRadius: '20px', fontSize: '13px', fontWeight: '600' }}>
                          🏢 {selectedAssoc.nom}
                        </span>
                        <span style={{ 
                          background: benchmarkType === 'fin_annee' ? 'rgba(255,152,0,0.2)' : benchmarkType === 'ifi' ? 'rgba(156,39,176,0.2)' : 'rgba(76,175,80,0.2)',
                          color: benchmarkType === 'fin_annee' ? '#ffb74d' : benchmarkType === 'ifi' ? '#ce93d8' : '#81c784',
                          padding: '8px 16px',
                          borderRadius: '20px',
                          fontSize: '13px',
                          fontWeight: '600'
                        }}>
                          {benchmarkType === 'fin_annee' ? '🎄 Fin d\'année' : benchmarkType === 'ifi' ? '💎 IFI' : '📅 Annuelle'}
                        </span>
                      </div>
                    </div>
                    
                    <div style={{ background: 'linear-gradient(135deg, rgba(255,152,0,0.1) 0%, rgba(255,193,7,0.05) 100%)', borderRadius: '16px', padding: '20px', border: '1px solid rgba(255,152,0,0.2)', marginBottom: '24px' }}>
                      <p style={{ color: '#fff', fontSize: '16px', margin: 0 }}>
                        <strong style={{ color: '#ffb74d' }}>{selectedAssoc.nom}</strong> • {selectedAssoc.categorie} • {benchmarkType === 'fin_annee' ? 'Campagne FA 25 vs 24' : benchmarkType === 'ifi' ? 'Campagne IFI 25 vs 24' : 'Collecte annuelle 25 vs 24'}
                      </p>
                      <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '14px', margin: '8px 0 0' }}>
                        Votre évolution : <strong style={{ color: evolCollecte >= 0 ? '#4caf50' : '#ff5252' }}>{evolCollecte >= 0 ? '+' : ''}{evolCollecte.toFixed(1)}%</strong> sur le montant collecté • <strong style={{ color: evolDonMoyen >= 0 ? '#4caf50' : '#ff5252' }}>{evolDonMoyen >= 0 ? '+' : ''}{evolDonMoyen.toFixed(1)}%</strong> sur le don moyen
                      </p>
                    </div>
                    
                    {/* BADGES */}
                    {(() => {
                      const badges = [];
                      const allAssosSameType = dashboardAssociations.filter(a => a.typeCollecte === benchmarkType);
                      const sortedByEvol = [...allAssosSameType].sort((a, b) => {
                        const evolA = a.collecte2024 > 0 ? ((a.collecte2025 - a.collecte2024) / a.collecte2024 * 100) : 0;
                        const evolB = b.collecte2024 > 0 ? ((b.collecte2025 - b.collecte2024) / b.collecte2024 * 100) : 0;
                        return evolB - evolA;
                      });
                      const sortedByCollecte = [...allAssosSameType].sort((a, b) => b.collecte2025 - a.collecte2025);
                      const sortedByDonMoyen = [...allAssosSameType].sort((a, b) => {
                        const dmA = a.dons2025 > 0 ? a.collecte2025 / a.dons2025 : 0;
                        const dmB = b.dons2025 > 0 ? b.collecte2025 / b.dons2025 : 0;
                        return dmB - dmA;
                      });
                      
                      const rankEvol = sortedByEvol.findIndex(a => a.visibleId === selectedAssoc.visibleId) + 1;
                      const rankCollecte = sortedByCollecte.findIndex(a => a.visibleId === selectedAssoc.visibleId) + 1;
                      const rankDonMoyen = sortedByDonMoyen.findIndex(a => a.visibleId === selectedAssoc.visibleId) + 1;
                      
                      if (rankEvol === 1) badges.push({ icon: '🚀', label: 'Meilleure progression', color: '#4caf50' });
                      else if (rankEvol <= 3) badges.push({ icon: '📈', label: 'Top 3 progression', color: '#8bc34a' });
                      else if (rankEvol <= 5) badges.push({ icon: '✨', label: 'Top 5 progression', color: '#ffc107' });
                      
                      if (rankCollecte <= 5) badges.push({ icon: '💎', label: 'Top 5 collecte', color: '#00d9ff' });
                      if (rankDonMoyen <= 3) badges.push({ icon: '💰', label: 'Top 3 don moyen', color: '#9c27b0' });
                      if (evolCollecte > 0 && evolDonMoyen > 0) badges.push({ icon: '⭐', label: 'Double croissance', color: '#ff9800' });
                      if (selectedAssoc.collecte2025 >= 1000000) badges.push({ icon: '🏆', label: 'Club des M€', color: '#ffd700' });
                      
                      return badges.length > 0 ? (
                        <div style={{ background: 'rgba(255,255,255,0.03)', borderRadius: '16px', padding: '20px', border: '1px solid rgba(255,255,255,0.06)', marginBottom: '24px' }}>
                          <h3 style={{ fontSize: '16px', marginBottom: '16px', color: '#ffc107' }}>🏅 Vos badges</h3>
                          <div style={{ display: 'flex', gap: '12px', flexWrap: 'wrap' }}>
                            {badges.map((badge, i) => (
                              <div key={i} style={{ background: `${badge.color}15`, border: `1px solid ${badge.color}30`, borderRadius: '12px', padding: '12px 16px', display: 'flex', alignItems: 'center', gap: '8px' }}>
                                <span style={{ fontSize: '24px' }}>{badge.icon}</span>
                                <span style={{ color: badge.color, fontWeight: '600', fontSize: '14px' }}>{badge.label}</span>
                              </div>
                            ))}
                          </div>
                        </div>
                      ) : null;
                    })()}
                    
                    {/* CLASSEMENT ANONYMISÉ */}
                    {(() => {
                      const allAssosSameType = dashboardAssociations.filter(a => a.typeCollecte === benchmarkType);
                      const total = allAssosSameType.length;
                      
                      const sortedByEvol = [...allAssosSameType].sort((a, b) => {
                        const evolA = a.collecte2024 > 0 ? ((a.collecte2025 - a.collecte2024) / a.collecte2024 * 100) : 0;
                        const evolB = b.collecte2024 > 0 ? ((b.collecte2025 - b.collecte2024) / b.collecte2024 * 100) : 0;
                        return evolB - evolA;
                      });
                      const sortedByCollecte = [...allAssosSameType].sort((a, b) => b.collecte2025 - a.collecte2025);
                      
                      const rankEvol = sortedByEvol.findIndex(a => a.visibleId === selectedAssoc.visibleId) + 1;
                      const rankCollecte = sortedByCollecte.findIndex(a => a.visibleId === selectedAssoc.visibleId) + 1;
                      
                      const getBarColor = (rank, total) => {
                        const pct = (total - rank + 1) / total;
                        if (pct >= 0.8) return '#4caf50';
                        if (pct >= 0.6) return '#8bc34a';
                        if (pct >= 0.4) return '#ffc107';
                        if (pct >= 0.2) return '#ff9800';
                        return '#ff5252';
                      };
                      
                      return (
                        <div style={{ background: 'rgba(255,255,255,0.03)', borderRadius: '16px', padding: '20px', border: '1px solid rgba(255,255,255,0.06)', marginBottom: '24px' }}>
                          <h3 style={{ fontSize: '16px', marginBottom: '16px', color: '#00d9ff' }}>📊 Votre classement (anonymisé)</h3>
                          <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '20px' }}>
                            <div>
                              <p style={{ color: 'rgba(255,255,255,0.6)', fontSize: '13px', margin: '0 0 8px' }}>Évolution collecte</p>
                              <div style={{ display: 'flex', alignItems: 'center', gap: '12px' }}>
                                <span style={{ fontSize: '22px', fontWeight: '700', color: getBarColor(rankEvol, total) }}>{rankEvol}<sup style={{ fontSize: '14px' }}>e</sup></span>
                                <span style={{ color: 'rgba(255,255,255,0.5)', fontSize: '14px' }}>sur {total}</span>
                              </div>
                              <div style={{ background: 'rgba(255,255,255,0.1)', borderRadius: '4px', height: '8px', marginTop: '8px', overflow: 'hidden' }}>
                                <div style={{ width: `${((total - rankEvol + 1) / total) * 100}%`, height: '100%', background: getBarColor(rankEvol, total), borderRadius: '4px' }}></div>
                              </div>
                            </div>
                            <div>
                              <p style={{ color: 'rgba(255,255,255,0.6)', fontSize: '13px', margin: '0 0 8px' }}>Montant collecté 2025</p>
                              <div style={{ display: 'flex', alignItems: 'center', gap: '12px' }}>
                                <span style={{ fontSize: '22px', fontWeight: '700', color: getBarColor(rankCollecte, total) }}>{rankCollecte}<sup style={{ fontSize: '14px' }}>e</sup></span>
                                <span style={{ color: 'rgba(255,255,255,0.5)', fontSize: '14px' }}>sur {total}</span>
                              </div>
                              <div style={{ background: 'rgba(255,255,255,0.1)', borderRadius: '4px', height: '8px', marginTop: '8px', overflow: 'hidden' }}>
                                <div style={{ width: `${((total - rankCollecte + 1) / total) * 100}%`, height: '100%', background: getBarColor(rankCollecte, total), borderRadius: '4px' }}></div>
                              </div>
                            </div>
                          </div>
                        </div>
                      );
                    })()}

                    {/* BENCHMARK CARDS */}
                    <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(320px, 1fr))', gap: '16px', marginBottom: '24px' }}>
                      {renderBenchmarkCard('📊 Dans votre secteur', assocsSameCategorie.length, selectedAssoc.categorie, evolMarcheCat, evolDmMarcheCat, moyEvolCollecteCat, moyEvolDmCat)}
                      {renderBenchmarkCard('🌍 Tous secteurs', assocsSameType.length, 'Toutes assos', evolMarcheGlobal, evolDmMarcheGlobal, moyEvolCollecteGlobal, moyEvolDmGlobal)}
                    </div>
                    
                    <div style={{ background: 'rgba(255,255,255,0.02)', borderRadius: '10px', padding: '12px 16px' }}>
                      <p style={{ color: 'rgba(255,255,255,0.4)', fontSize: '11px', margin: 0, textAlign: 'center', fontStyle: 'italic' }}>
                        💡 Marché global = pondéré • Moyenne = chaque asso compte pareil
                      </p>
                    </div>
                  </>
                );
              })()}
            </>
          )}

          {activeTab === 'projections' && (
            <>
              {/* ÉTAPE 1 : Choix du client */}
              {projectionStep === 1 && (
                <div style={{ textAlign: 'center', padding: '40px 20px' }}>
                  <h1 style={{ fontSize: '32px', fontWeight: '700', marginBottom: '12px', background: 'linear-gradient(135deg, #9c27b0, #ba68c8)', WebkitBackgroundClip: 'text', WebkitTextFillColor: 'transparent' }}>🔮 Projections 2026 & Vision 2030</h1>
                  <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '16px', marginBottom: '48px' }}>Sélectionnez le client à analyser</p>
                  
                  <div style={{ maxWidth: '600px', margin: '0 auto' }}>
                    <div style={{ background: 'rgba(255,255,255,0.03)', borderRadius: '20px', padding: '32px', border: '1px solid rgba(255,255,255,0.06)' }}>
                      <label style={{ display: 'block', color: 'rgba(255,255,255,0.6)', fontSize: '14px', marginBottom: '12px', textAlign: 'left' }}>🏢 Client</label>
                      <select 
                        value={projectionClientId} 
                        onChange={(e) => setProjectionClientId(e.target.value)} 
                        style={{ width: '100%', padding: '16px 20px', background: 'rgba(255,255,255,0.05)', border: '2px solid rgba(156,39,176,0.3)', borderRadius: '12px', color: '#fff', fontSize: '16px', cursor: 'pointer', marginBottom: '24px' }}
                      >
                        <option value="">-- Sélectionner un client --</option>
                        {firebaseAssociations.map(a => <option key={a.id} value={a.id}>{a.nom}</option>)}
                      </select>
                      
                      <button 
                        onClick={() => { if (projectionClientId) setProjectionStep(2); }}
                        disabled={!projectionClientId}
                        style={{ 
                          width: '100%', 
                          padding: '16px', 
                          background: projectionClientId ? 'linear-gradient(135deg, #9c27b0, #ba68c8)' : 'rgba(255,255,255,0.1)', 
                          border: 'none', 
                          borderRadius: '12px', 
                          color: '#fff', 
                          fontSize: '16px', 
                          fontWeight: '600', 
                          cursor: projectionClientId ? 'pointer' : 'not-allowed',
                          display: 'flex',
                          alignItems: 'center',
                          justifyContent: 'center',
                          gap: '10px'
                        }}
                      >
                        Continuer →
                      </button>
                    </div>
                  </div>
                </div>
              )}

              {/* ÉTAPE 2 : Choix du type de campagne */}
              {projectionStep === 2 && (
                <div style={{ textAlign: 'center', padding: '40px 20px' }}>
                  <button 
                    onClick={() => setProjectionStep(1)}
                    style={{ background: 'rgba(255,255,255,0.1)', border: 'none', borderRadius: '10px', padding: '10px 20px', color: '#fff', fontSize: '14px', cursor: 'pointer', marginBottom: '24px' }}
                  >
                    ← Retour
                  </button>
                  
                  <h1 style={{ fontSize: '28px', fontWeight: '700', marginBottom: '8px', color: '#fff' }}>
                    Projections pour <span style={{ color: '#00d9ff' }}>{firebaseAssociations.find(a => a.id === projectionClientId)?.nom}</span>
                  </h1>
                  <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '16px', marginBottom: '48px' }}>Quelle campagne souhaitez-vous projeter ?</p>
                  
                  <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(280px, 1fr))', gap: '24px', maxWidth: '1000px', margin: '0 auto' }}>
                    {/* FA */}
                    {(() => {
                      const client = firebaseAssociations.find(a => a.id === projectionClientId);
                      const hasFA = client?.campagnes?.fa;
                      return (
                        <div 
                          onClick={() => { if (hasFA) { setProjectionType('fin_annee'); setProjectionStep(3); setProjectionLaunched(false); } }}
                          style={{ 
                            background: hasFA ? 'linear-gradient(135deg, rgba(255,152,0,0.15) 0%, rgba(255,193,7,0.1) 100%)' : 'rgba(255,255,255,0.02)',
                            borderRadius: '20px', 
                            padding: '40px 32px', 
                            border: hasFA ? '2px solid rgba(255,152,0,0.3)' : '2px solid rgba(255,255,255,0.1)',
                            cursor: hasFA ? 'pointer' : 'not-allowed',
                            transition: 'all 0.3s',
                            opacity: hasFA ? 1 : 0.5
                          }}
                          onMouseOver={(e) => { if (hasFA) { e.currentTarget.style.transform = 'translateY(-8px)'; e.currentTarget.style.boxShadow = '0 20px 40px rgba(255,152,0,0.2)'; } }}
                          onMouseOut={(e) => { e.currentTarget.style.transform = 'translateY(0)'; e.currentTarget.style.boxShadow = 'none'; }}
                        >
                          <div style={{ fontSize: '56px', marginBottom: '20px' }}>🎄</div>
                          <h3 style={{ fontSize: '22px', fontWeight: '700', color: hasFA ? '#ffb74d' : 'rgba(255,255,255,0.3)', marginBottom: '8px' }}>Fin d'année</h3>
                          <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '14px', margin: 0 }}>
                            {hasFA ? 'Campagne FA 25 vs 24' : 'Pas de données FA'}
                          </p>
                        </div>
                      );
                    })()}
                    
                    {/* IFI */}
                    {(() => {
                      const client = firebaseAssociations.find(a => a.id === projectionClientId);
                      const hasIFI = client?.campagnes?.ifi;
                      return (
                        <div 
                          onClick={() => { if (hasIFI) { setProjectionType('ifi'); setProjectionStep(3); setProjectionLaunched(false); } }}
                          style={{ 
                            background: hasIFI ? 'linear-gradient(135deg, rgba(156,39,176,0.15) 0%, rgba(186,104,200,0.1) 100%)' : 'rgba(255,255,255,0.02)',
                            borderRadius: '20px', 
                            padding: '40px 32px', 
                            border: hasIFI ? '2px solid rgba(156,39,176,0.3)' : '2px solid rgba(255,255,255,0.1)',
                            cursor: hasIFI ? 'pointer' : 'not-allowed',
                            transition: 'all 0.3s',
                            opacity: hasIFI ? 1 : 0.5
                          }}
                          onMouseOver={(e) => { if (hasIFI) { e.currentTarget.style.transform = 'translateY(-8px)'; e.currentTarget.style.boxShadow = '0 20px 40px rgba(156,39,176,0.2)'; } }}
                          onMouseOut={(e) => { e.currentTarget.style.transform = 'translateY(0)'; e.currentTarget.style.boxShadow = 'none'; }}
                        >
                          <div style={{ fontSize: '56px', marginBottom: '20px' }}>💎</div>
                          <h3 style={{ fontSize: '22px', fontWeight: '700', color: hasIFI ? '#ce93d8' : 'rgba(255,255,255,0.3)', marginBottom: '8px' }}>IFI</h3>
                          <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '14px', margin: 0 }}>
                            {hasIFI ? 'Campagne IFI 25 vs 24' : 'Pas de données IFI'}
                          </p>
                        </div>
                      );
                    })()}
                    
                    {/* Annuelle */}
                    {(() => {
                      const client = firebaseAssociations.find(a => a.id === projectionClientId);
                      const hasAnnuelle = client?.campagnes?.annuelle;
                      return (
                        <div 
                          onClick={() => { if (hasAnnuelle) { setProjectionType('annuelle'); setProjectionStep(3); setProjectionLaunched(false); } }}
                          style={{ 
                            background: hasAnnuelle ? 'linear-gradient(135deg, rgba(76,175,80,0.15) 0%, rgba(129,199,132,0.1) 100%)' : 'rgba(255,255,255,0.02)',
                            borderRadius: '20px', 
                            padding: '40px 32px', 
                            border: hasAnnuelle ? '2px solid rgba(76,175,80,0.3)' : '2px solid rgba(255,255,255,0.1)',
                            cursor: hasAnnuelle ? 'pointer' : 'not-allowed',
                            transition: 'all 0.3s',
                            opacity: hasAnnuelle ? 1 : 0.5
                          }}
                          onMouseOver={(e) => { if (hasAnnuelle) { e.currentTarget.style.transform = 'translateY(-8px)'; e.currentTarget.style.boxShadow = '0 20px 40px rgba(76,175,80,0.2)'; } }}
                          onMouseOut={(e) => { e.currentTarget.style.transform = 'translateY(0)'; e.currentTarget.style.boxShadow = 'none'; }}
                        >
                          <div style={{ fontSize: '56px', marginBottom: '20px' }}>📅</div>
                          <h3 style={{ fontSize: '22px', fontWeight: '700', color: hasAnnuelle ? '#81c784' : 'rgba(255,255,255,0.3)', marginBottom: '8px' }}>Annuelle</h3>
                          <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '14px', margin: 0 }}>
                            {hasAnnuelle ? 'Collecte annuelle 25 vs 24' : 'Pas de données annuelles'}
                          </p>
                        </div>
                      );
                    })()}
                  </div>
                </div>
              )}

              {/* ÉTAPE 3 : Résultats des projections */}
              {projectionStep === 3 && (
                <>
                  <div style={{ display: 'flex', alignItems: 'center', gap: '16px', marginBottom: '24px', flexWrap: 'wrap' }}>
                    <button onClick={() => { setProjectionStep(2); setProjectionLaunched(false); }} style={{ background: 'rgba(255,255,255,0.1)', border: 'none', borderRadius: '10px', padding: '10px 16px', color: '#fff', fontSize: '14px', cursor: 'pointer' }}>← Retour</button>
                    <span style={{ background: 'rgba(0,217,255,0.2)', color: '#00d9ff', padding: '8px 16px', borderRadius: '20px', fontSize: '14px', fontWeight: '600' }}>
                      🏢 {firebaseAssociations.find(a => a.id === projectionClientId)?.nom}
                    </span>
                    <span style={{ 
                      background: projectionType === 'fin_annee' ? 'rgba(255,152,0,0.2)' : projectionType === 'ifi' ? 'rgba(156,39,176,0.2)' : 'rgba(76,175,80,0.2)',
                      color: projectionType === 'fin_annee' ? '#ffb74d' : projectionType === 'ifi' ? '#ce93d8' : '#81c784',
                      padding: '8px 16px',
                      borderRadius: '20px',
                      fontSize: '14px',
                      fontWeight: '600'
                    }}>
                      {projectionType === 'fin_annee' ? '🎄 Fin d\'année' : projectionType === 'ifi' ? '💎 IFI' : '📅 Annuelle'}
                    </span>
                  </div>

                  {!projectionLaunched ? (
                    <div style={{ background: 'linear-gradient(135deg, rgba(156,39,176,0.1) 0%, rgba(103,58,183,0.1) 100%)', borderRadius: '20px', padding: '60px 40px', border: '1px solid rgba(156,39,176,0.2)', textAlign: 'center' }}>
                      {projectionLoading ? (
                        <>
                          <div style={{ fontSize: '80px', marginBottom: '24px', animation: 'bounce 0.6s infinite alternate' }}>🚀</div>
                          <style>{`@keyframes bounce { 0% { transform: translateY(0); } 100% { transform: translateY(-20px); } }`}</style>
                          <h3 style={{ color: '#ba68c8', fontSize: '20px', marginBottom: '16px' }}>Calcul des projections en cours...</h3>
                          <div style={{ display: 'flex', justifyContent: 'center', gap: '8px', marginBottom: '20px' }}>
                            {[0, 1, 2].map(i => (
                              <div key={i} style={{ width: '12px', height: '12px', background: '#ba68c8', borderRadius: '50%', animation: `pulse 1s infinite ${i * 0.2}s` }}></div>
                            ))}
                          </div>
                          <style>{`@keyframes pulse { 0%, 100% { opacity: 0.3; transform: scale(0.8); } 50% { opacity: 1; transform: scale(1.2); } }`}</style>
                          <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '13px' }}>Analyse des données et génération des projections...</p>
                        </>
                      ) : (
                        <>
                          <div style={{ fontSize: '72px', marginBottom: '24px' }}>🚀</div>
                          <h3 style={{ color: '#fff', fontSize: '20px', marginBottom: '12px' }}>Prêt à lancer les projections ?</h3>
                          <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '14px', marginBottom: '28px' }}>
                            Les projections seront calculées pour <strong style={{ color: '#00d9ff' }}>{firebaseAssociations.find(a => a.id === projectionClientId)?.nom}</strong>
                          </p>
                          <button 
                            onClick={() => {
                              setProjectionLoading(true);
                              setTimeout(() => {
                                setProjectionLoading(false);
                                setProjectionLaunched(true);
                              }, 2500);
                            }}
                            style={{ 
                              padding: '16px 40px', 
                              background: 'linear-gradient(135deg, #9c27b0 0%, #673ab7 100%)', 
                              border: 'none', 
                              borderRadius: '12px', 
                              color: '#fff', 
                              fontSize: '16px', 
                              fontWeight: '600', 
                              cursor: 'pointer',
                              display: 'flex',
                              alignItems: 'center',
                              gap: '10px',
                              margin: '0 auto',
                              boxShadow: '0 4px 20px rgba(156,39,176,0.4)'
                            }}
                          >
                            <span style={{ fontSize: '20px' }}>🚀</span> Lancer la projection
                          </button>
                        </>
                      )}
                    </div>
                  ) : (() => {
                    // Récupérer les données du client pour le type sélectionné
                    const firebaseClient = firebaseAssociations.find(a => a.id === projectionClientId);
                    const campagneKey = projectionType === 'fin_annee' ? 'fa' : projectionType;
                    const campagneData = firebaseClient?.campagnes?.[campagneKey];
                    
                    if (!campagneData) return <p style={{ color: '#ff5252' }}>Données non disponibles</p>;
                    
                    const client = {
                      nom: firebaseClient.nom,
                      categorie: firebaseClient.secteur,
                      collecte2024: campagneData.collecte2024 || 0,
                      collecte2025: campagneData.collecte2025 || 0,
                      dons2024: campagneData.dons2024 || 0,
                      dons2025: campagneData.dons2025 || 0
                    };
                    
                    // Calcul évolution 2024→2025
                    const evol2025 = client.collecte2024 > 0 ? ((client.collecte2025 - client.collecte2024) / client.collecte2024 * 100) : 0;
                    const dm2024 = client.dons2024 > 0 ? client.collecte2024 / client.dons2024 : 0;
                    const dm2025 = client.dons2025 > 0 ? client.collecte2025 / client.dons2025 : 0;
                    
                    // Calcul taux projection 2026
                    let tauxProjection2026;
                    if (evol2025 >= 15) {
                      tauxProjection2026 = 16 + (client.collecte2025 < 1000000 ? 1 : 0.5);
                    } else if (evol2025 < 10) {
                      if (client.collecte2025 < 500000) tauxProjection2026 = 13;
                      else if (client.collecte2025 < 1000000) tauxProjection2026 = 12;
                      else tauxProjection2026 = 11;
                    } else {
                      tauxProjection2026 = evol2025 * 0.95;
                    }
                    
                    // Projection 2026
                    const collecte2026 = Math.round(client.collecte2025 * (1 + tauxProjection2026 / 100));
                    const dons2026 = Math.round(client.dons2025 * (1 + (tauxProjection2026 * 0.85) / 100));
                    const dm2026 = dons2026 > 0 ? Math.round(collecte2026 / dons2026) : 0;
                    
                    // Vision 2030
                    let tauxAnnuel2030;
                    if (evol2025 >= 15) tauxAnnuel2030 = 14;
                    else if (evol2025 < 10) {
                      if (client.collecte2025 < 500000) tauxAnnuel2030 = 12;
                      else if (client.collecte2025 < 1000000) tauxAnnuel2030 = 11;
                      else tauxAnnuel2030 = 10;
                    } else {
                      tauxAnnuel2030 = evol2025 * 0.85;
                    }
                    
                    let collecte = client.collecte2025;
                    let dons = client.dons2025;
                    const trajectory = [{ year: 2025, collecte: client.collecte2025, dons: client.dons2025 }];
                    for (let i = 1; i <= 5; i++) {
                      const tauxAnnee = tauxAnnuel2030 * (1 - (i - 1) * 0.02);
                      collecte = Math.round(collecte * (1 + tauxAnnee / 100));
                      dons = Math.round(dons * (1 + (tauxAnnee * 0.85) / 100));
                      trajectory.push({ year: 2025 + i, collecte, dons });
                    }
                    
                    const collecte2030 = trajectory[5].collecte;
                    const dons2030 = trajectory[5].dons;
                    const dm2030 = dons2030 > 0 ? Math.round(collecte2030 / dons2030) : 0;
                    const croissance5ans = client.collecte2025 > 0 ? ((collecte2030 / client.collecte2025) - 1) * 100 : 0;
                    
                    return (
                      <>
                        {/* SITUATION ACTUELLE */}
                        <div style={{ background: 'rgba(255,255,255,0.03)', borderRadius: '16px', padding: '20px', border: '1px solid rgba(255,255,255,0.06)', marginBottom: '24px' }}>
                          <h3 style={{ fontSize: '14px', marginBottom: '16px', color: '#fff' }}>📊 Situation actuelle (2024 → 2025)</h3>
                          <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(140px, 1fr))', gap: '12px' }}>
                            <div style={{ background: 'rgba(0,0,0,0.2)', borderRadius: '10px', padding: '14px', textAlign: 'center' }}>
                              <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '10px', margin: '0 0 4px' }}>Collecte 2024</p>
                              <p style={{ color: '#fff', fontSize: '18px', fontWeight: '700', margin: 0 }}>{formatMontant(client.collecte2024)}</p>
                            </div>
                            <div style={{ background: 'rgba(0,0,0,0.2)', borderRadius: '10px', padding: '14px', textAlign: 'center' }}>
                              <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '10px', margin: '0 0 4px' }}>Collecte 2025</p>
                              <p style={{ color: '#00d9ff', fontSize: '18px', fontWeight: '700', margin: 0 }}>{formatMontant(client.collecte2025)}</p>
                            </div>
                            <div style={{ background: 'rgba(0,0,0,0.2)', borderRadius: '10px', padding: '14px', textAlign: 'center' }}>
                              <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '10px', margin: '0 0 4px' }}>Évolution</p>
                              <p style={{ color: evol2025 >= 0 ? '#4caf50' : '#ff5252', fontSize: '18px', fontWeight: '700', margin: 0 }}>{evol2025 >= 0 ? '+' : ''}{evol2025.toFixed(1)}%</p>
                            </div>
                          </div>
                        </div>
                        
                        {/* PROJECTION 2026 */}
                        <div style={{ background: 'linear-gradient(135deg, rgba(156,39,176,0.15) 0%, rgba(103,58,183,0.1) 100%)', borderRadius: '16px', padding: '20px', border: '1px solid rgba(156,39,176,0.25)', marginBottom: '24px' }}>
                          <h3 style={{ fontSize: '14px', marginBottom: '16px', color: '#ba68c8' }}>🚀 Projection 2026</h3>
                          <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(140px, 1fr))', gap: '12px' }}>
                            <div style={{ background: 'rgba(0,0,0,0.2)', borderRadius: '10px', padding: '14px', textAlign: 'center' }}>
                              <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '10px', margin: '0 0 4px' }}>Collecte projetée</p>
                              <p style={{ color: '#ba68c8', fontSize: '18px', fontWeight: '700', margin: 0 }}>{formatMontant(collecte2026)}</p>
                            </div>
                            <div style={{ background: 'rgba(0,0,0,0.2)', borderRadius: '10px', padding: '14px', textAlign: 'center' }}>
                              <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '10px', margin: '0 0 4px' }}>Dons projetés</p>
                              <p style={{ color: '#ba68c8', fontSize: '18px', fontWeight: '700', margin: 0 }}>{formatNumber(dons2026)}</p>
                            </div>
                            <div style={{ background: 'rgba(0,0,0,0.2)', borderRadius: '10px', padding: '14px', textAlign: 'center' }}>
                              <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '10px', margin: '0 0 4px' }}>Croissance estimée</p>
                              <p style={{ color: '#4caf50', fontSize: '18px', fontWeight: '700', margin: 0 }}>+{tauxProjection2026.toFixed(1)}%</p>
                            </div>
                          </div>
                        </div>
                        
                        {/* VISION 2030 */}
                        <div style={{ background: 'linear-gradient(135deg, rgba(255,193,7,0.1) 0%, rgba(255,152,0,0.1) 100%)', borderRadius: '16px', padding: '20px', border: '1px solid rgba(255,193,7,0.25)', marginBottom: '24px' }}>
                          <h3 style={{ fontSize: '14px', marginBottom: '16px', color: '#ffc107' }}>🌟 Vision 2030</h3>
                          <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(140px, 1fr))', gap: '12px' }}>
                            <div style={{ background: 'rgba(0,0,0,0.2)', borderRadius: '10px', padding: '14px', textAlign: 'center' }}>
                              <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '10px', margin: '0 0 4px' }}>Collecte 2030</p>
                              <p style={{ color: '#ffc107', fontSize: '18px', fontWeight: '700', margin: 0 }}>{formatMontant(collecte2030)}</p>
                            </div>
                            <div style={{ background: 'rgba(0,0,0,0.2)', borderRadius: '10px', padding: '14px', textAlign: 'center' }}>
                              <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '10px', margin: '0 0 4px' }}>Don moyen 2030</p>
                              <p style={{ color: '#ffc107', fontSize: '18px', fontWeight: '700', margin: 0 }}>{dm2030} €</p>
                            </div>
                            <div style={{ background: 'rgba(0,0,0,0.2)', borderRadius: '10px', padding: '14px', textAlign: 'center' }}>
                              <p style={{ color: 'rgba(255,255,255,0.5)', fontSize: '10px', margin: '0 0 4px' }}>Croissance 5 ans</p>
                              <p style={{ color: '#4caf50', fontSize: '18px', fontWeight: '700', margin: 0 }}>+{croissance5ans.toFixed(0)}%</p>
                            </div>
                          </div>
                        </div>
                        
                        {/* TRAJECTOIRE */}
                        <div id="trajectory-chart" style={{ background: 'rgba(255,255,255,0.03)', borderRadius: '16px', padding: '20px', border: '1px solid rgba(255,255,255,0.06)', marginBottom: '24px' }}>
                          <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '16px' }}>
                            <h3 style={{ fontSize: '14px', color: '#fff', margin: 0 }}>📈 Trajectoire de croissance</h3>
                            <div style={{ display: 'flex', gap: '8px' }}>
                              <button onClick={() => { const el = document.getElementById('trajectory-chart'); if (el && window.html2canvas) { html2canvas(el, { backgroundColor: '#1a1a2e' }).then(canvas => { canvas.toBlob(blob => { navigator.clipboard.write([new ClipboardItem({ 'image/png': blob })]); alert('📋 Graphique copié !'); }); }); } }} style={{ padding: '6px 12px', background: 'rgba(0,217,255,0.1)', border: '1px solid rgba(0,217,255,0.3)', borderRadius: '6px', color: '#00d9ff', fontSize: '11px', cursor: 'pointer' }}>📋 Copier</button>
                              <button onClick={() => { const el = document.getElementById('trajectory-chart'); if (el && window.html2canvas) { html2canvas(el, { backgroundColor: '#1a1a2e' }).then(canvas => { const link = document.createElement('a'); link.download = `trajectoire-${client.nom}.png`; link.href = canvas.toDataURL(); link.click(); }); } }} style={{ padding: '6px 12px', background: 'rgba(76,175,80,0.1)', border: '1px solid rgba(76,175,80,0.3)', borderRadius: '6px', color: '#4caf50', fontSize: '11px', cursor: 'pointer' }}>📥 Télécharger</button>
                            </div>
                          </div>
                          <div style={{ display: 'flex', alignItems: 'flex-end', gap: '8px', height: '180px' }}>
                            {trajectory.map((item, i) => {
                              const maxCollecte = trajectory[trajectory.length - 1].collecte;
                              const minCollecte = trajectory[0].collecte;
                              const heightPercent = 40 + ((item.collecte - minCollecte) / (maxCollecte - minCollecte)) * 60;
                              const colors = ['#00d9ff', '#ba68c8', '#9c27b0', '#ff9800', '#ff5722', '#ffc107'];
                              return (
                                <div key={i} style={{ flex: 1, display: 'flex', flexDirection: 'column', alignItems: 'center', height: '100%', justifyContent: 'flex-end' }}>
                                  <div style={{ background: colors[i], width: '100%', height: `${heightPercent}%`, borderRadius: '8px 8px 0 0', display: 'flex', flexDirection: 'column', alignItems: 'center', justifyContent: 'center', padding: '8px 4px' }}>
                                    <p style={{ color: '#fff', fontSize: '18px', fontWeight: '800', margin: 0, textShadow: '0 2px 4px rgba(0,0,0,0.5)' }}>{(item.collecte / 1000000).toFixed(2)}</p>
                                    <p style={{ color: 'rgba(255,255,255,0.85)', fontSize: '11px', fontWeight: '600', margin: 0 }}>M€</p>
                                  </div>
                                  <p style={{ color: colors[i], fontSize: '13px', fontWeight: '700', margin: '8px 0 0' }}>{item.year}</p>
                                </div>
                              );
                            })}
                          </div>
                        </div>
                        
                        {/* MÉTHODE */}
                        <div style={{ padding: '12px', background: 'rgba(255,255,255,0.02)', borderRadius: '10px', border: '1px solid rgba(255,255,255,0.05)' }}>
                          <p style={{ color: 'rgba(255,255,255,0.4)', fontSize: '11px', margin: 0, fontStyle: 'italic' }}>
                            💡 <strong>Méthode :</strong> Évol ≥15% → projection 16-17% • Évol &lt;10% → projection 11-13% selon taille • Vision 2030 : taux annuel avec légère décroissance
                          </p>
                        </div>
                      </>
                    );
                  })()}
                </>
              )}
            </>
          )}
        </main>
      </div>
      
      {/* MODAL PERSONNALISÉ - Remplace alert/confirm */}
      {customModal.show && (
        <div style={{ 
          position: 'fixed', top: 0, left: 0, right: 0, bottom: 0, 
          background: 'rgba(0,0,0,0.85)', 
          display: 'flex', alignItems: 'center', justifyContent: 'center', 
          zIndex: 99999, padding: '20px',
          animation: 'fadeIn 0.2s ease'
        }}>
          <style>{`
            @keyframes fadeIn { from { opacity: 0; } to { opacity: 1; } }
            @keyframes slideUp { from { transform: translateY(20px); opacity: 0; } to { transform: translateY(0); opacity: 1; } }
            @keyframes modalPulse { 0%, 100% { transform: scale(1); } 50% { transform: scale(1.05); } }
            @keyframes shake { 0%, 100% { transform: translateX(0); } 20%, 60% { transform: translateX(-5px); } 40%, 80% { transform: translateX(5px); } }
          `}</style>
          <div style={{ 
            background: 'linear-gradient(135deg, #1a1a2e 0%, #16213e 100%)', 
            borderRadius: '24px', 
            padding: '0', 
            maxWidth: '450px', 
            width: '100%', 
            border: customModal.type === 'success' ? '2px solid rgba(76,175,80,0.4)' : customModal.type === 'error' ? '2px solid rgba(255,82,82,0.4)' : '2px solid rgba(255,152,0,0.4)',
            boxShadow: customModal.type === 'success' ? '0 25px 80px rgba(76,175,80,0.3)' : customModal.type === 'error' ? '0 25px 80px rgba(255,82,82,0.3)' : '0 25px 80px rgba(255,152,0,0.3)',
            overflow: 'hidden',
            animation: customModal.type === 'error' ? 'slideUp 0.3s ease, shake 0.5s ease' : 'slideUp 0.3s ease'
          }}>
            {/* Header avec icône */}
            <div style={{ 
              background: customModal.type === 'success' 
                ? 'linear-gradient(135deg, rgba(76,175,80,0.2) 0%, rgba(129,199,132,0.1) 100%)' 
                : customModal.type === 'error'
                ? 'linear-gradient(135deg, rgba(255,82,82,0.2) 0%, rgba(255,82,82,0.1) 100%)'
                : 'linear-gradient(135deg, rgba(255,152,0,0.2) 0%, rgba(255,193,7,0.1) 100%)',
              padding: '32px 24px',
              textAlign: 'center'
            }}>
              <div style={{ 
                width: '80px', height: '80px', 
                background: customModal.type === 'success' 
                  ? 'linear-gradient(135deg, #4caf50 0%, #66bb6a 100%)' 
                  : customModal.type === 'error'
                  ? 'linear-gradient(135deg, #ff5252 0%, #ff1744 100%)'
                  : 'linear-gradient(135deg, #ff9800 0%, #ffc107 100%)',
                borderRadius: '50%', 
                margin: '0 auto 20px', 
                display: 'flex', alignItems: 'center', justifyContent: 'center',
                fontSize: '40px',
                boxShadow: customModal.type === 'success' 
                  ? '0 10px 40px rgba(76,175,80,0.4)' 
                  : customModal.type === 'error'
                  ? '0 10px 40px rgba(255,82,82,0.4)'
                  : '0 10px 40px rgba(255,152,0,0.4)',
                animation: customModal.type === 'success' ? 'modalPulse 2s ease infinite' : 'none'
              }}>
                {customModal.type === 'success' ? '✓' : customModal.type === 'error' ? '✕' : '⚠️'}
              </div>
              <h3 style={{ 
                color: '#fff', 
                fontSize: '22px', 
                fontWeight: '700', 
                margin: '0 0 8px',
                letterSpacing: '-0.3px'
              }}>
                {customModal.title}
              </h3>
              <p style={{ 
                color: 'rgba(255,255,255,0.7)', 
                fontSize: '15px', 
                margin: 0,
                lineHeight: '1.5'
              }}>
                {customModal.message}
              </p>
            </div>
            
            {/* Détails (si présents) */}
            {customModal.details && customModal.details.length > 0 && (
              <div style={{ padding: '20px 24px', borderTop: '1px solid rgba(255,255,255,0.1)' }}>
                <div style={{ 
                  background: 'rgba(0,0,0,0.3)', 
                  borderRadius: '12px', 
                  padding: '16px',
                  maxHeight: '150px',
                  overflowY: 'auto'
                }}>
                  {customModal.details.map((detail, i) => (
                    <div key={i} style={{ 
                      display: 'flex', 
                      alignItems: 'center', 
                      gap: '10px',
                      padding: '8px 0',
                      borderBottom: i < customModal.details.length - 1 ? '1px solid rgba(255,255,255,0.05)' : 'none'
                    }}>
                      <span style={{ fontSize: '16px' }}>📋</span>
                      <span style={{ color: '#fff', fontSize: '14px', fontWeight: '500' }}>{detail}</span>
                    </div>
                  ))}
                </div>
              </div>
            )}
            
            {/* Boutons */}
            <div style={{ 
              padding: '20px 24px', 
              display: 'flex', 
              gap: '12px',
              background: 'rgba(0,0,0,0.2)'
            }}>
              {customModal.onCancel && (
                <button 
                  onClick={customModal.onCancel}
                  style={{ 
                    flex: 1, 
                    padding: '14px 24px', 
                    background: 'rgba(255,255,255,0.1)', 
                    border: '1px solid rgba(255,255,255,0.2)', 
                    borderRadius: '12px', 
                    color: '#fff', 
                    fontSize: '15px', 
                    fontWeight: '600', 
                    cursor: 'pointer',
                    transition: 'all 0.2s ease'
                  }}
                  onMouseOver={(e) => e.currentTarget.style.background = 'rgba(255,255,255,0.15)'}
                  onMouseOut={(e) => e.currentTarget.style.background = 'rgba(255,255,255,0.1)'}
                >
                  Annuler
                </button>
              )}
              <button 
                onClick={customModal.onConfirm}
                style={{ 
                  flex: 1, 
                  padding: '14px 24px', 
                  background: customModal.type === 'success' 
                    ? 'linear-gradient(135deg, #4caf50 0%, #66bb6a 100%)' 
                    : customModal.type === 'error'
                    ? 'linear-gradient(135deg, #ff5252 0%, #ff1744 100%)'
                    : 'linear-gradient(135deg, #ff9800 0%, #ffc107 100%)', 
                  border: 'none', 
                  borderRadius: '12px', 
                  color: '#fff', 
                  fontSize: '15px', 
                  fontWeight: '700', 
                  cursor: 'pointer',
                  boxShadow: customModal.type === 'success' 
                    ? '0 4px 15px rgba(76,175,80,0.4)' 
                    : customModal.type === 'error'
                    ? '0 4px 15px rgba(255,82,82,0.4)'
                    : '0 4px 15px rgba(255,152,0,0.4)',
                  transition: 'all 0.2s ease'
                }}
                onMouseOver={(e) => e.currentTarget.style.transform = 'translateY(-2px)'}
                onMouseOut={(e) => e.currentTarget.style.transform = 'translateY(0)'}
              >
                {customModal.type === 'success' || customModal.type === 'error' ? 'OK' : 'Confirmer'}
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}


export default App;
