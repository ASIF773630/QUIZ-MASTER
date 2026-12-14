
import { useState, useEffect } from 'react';
import './App.css';
import { signInWithEmailAndPassword } from "firebase/auth";
import { db, auth } from './firebase';
import * as XLSX from "xlsx";

import {
  addDoc,
  collection,
  serverTimestamp,
  getDocs,
  deleteDoc,
  doc
} from 'firebase/firestore';


const questions = [
  // EASY QUESTIONS

  {
    question: 'ലോക അറബി ഭാഷാ ദിനം എന്നാണ് ആചരിക്കുന്നത്?',
    options: [
      'ഡിസംബർ 10',
      'ഡിസംബർ 18',
      'നവംബർ 18',
      'ജനുവരി 18'
    ],
    answer: 1
  },
  {
    question: 'ഐക്യരാഷ്ട്രസഭയുടെ എത്രാമത്തെ ഔദ്യോഗിക ഭാഷയായാണ് അറബിയെ അംഗീകരിച്ചത്?',
    options: [
      'നാലാമത്തെ',
      'അഞ്ചാമത്തെ',
      'ആറാമത്തെ',
      'ഏഴാമത്തെ'
    ],
    answer: 2
  },
  {
    question: 'അറബി ഭാഷ ഏത് ഭാഷാ കുടുംബത്തിലാണ് ഉൾപ്പെടുന്നത്?',
    options: [
      'ഇന്തോ-യൂറോപ്യൻ',
      'സെമിറ്റിക്',
      'ദ്രാവിഡം',
      'സിനോ-ടിബറ്റൻ'
    ],
    answer: 1
  },
  {
    question: 'അറബി ഭാഷയുടെ കലാപരമായ സൗന്ദര്യത്തെ ലോകത്തിന് മുന്നിൽ അവതരിപ്പിക്കുന്ന പ്രധാന കലാരൂപം ഏതാണ്?',
    options: [
      'അറബി കാലിഗ്രാഫി',
      'ഒറിഗാമി',
      'ഫ്രെസ്കോ',
      'മോസൈക്'
    ],
    answer: 0
  },
  {
    question: 'അറബ് ലോകത്ത് വാർത്തകൾ, ഔദ്യോഗിക രേഖകൾ, പുസ്തകങ്ങൾ എന്നിവയ്ക്ക് പൊതുവായി ഉപയോഗിക്കുന്ന നിലവാരമുള്ള ഭാഷാരൂപം ഏതാണ്?',
    options: [
      'ആധുനിക സ്റ്റാൻഡേർഡ് അറബിക്',
      'അരമായ',
      'പേർഷ്യൻ',
      'ഹീബ്രു'
    ],
    answer: 0
  },
  {
    question: 'അറബി ഭാഷ ഏത് ദിശയിലേക്കാണ് എഴുതുന്നത്?',
    options: [
      'ഇടത്തുനിന്ന് വലത്തേക്ക്',
      'വലത്തുനിന്ന് ഇടത്തേക്ക്',
      'മുകളിൽ നിന്ന് താഴേക്ക്',
      'താഴെ നിന്ന് മുകളിലേക്ക്'
    ],
    answer: 1
  },

  // MEDIUM QUESTIONS

  {
    question: 'ഏത് വർഷമാണ് യു.എൻ പൊതുസഭ അറബിയെ ഔദ്യോഗിക ഭാഷയായി അംഗീകരിക്കാനുള്ള തീരുമാനം പാസാക്കിയത്?',
    options: [
      '1948',
      '1973',
      '1990',
      '2001'
    ],
    answer: 1
  },
  {
    question: 'യുനെസ്കോയുടെ നേതൃത്വത്തിൽ എല്ലാവർഷവും ഡിസംബർ 18 ലോക അറബി ഭാഷാ ദിനമായി സ്ഥിരമായി ആചരിച്ചു തുടങ്ങിയത് ഏത് വർഷം മുതലാണ്?',
    options: [
      '2005',
      '2010',
      '2012',
      '2018'
    ],
    answer: 2
  },
  {
    question: 'ലോക അറബി ഭാഷാ ദിനാചരണത്തിന്റെ പ്രധാന ലക്ഷ്യങ്ങളിൽ ഒന്നായി യുനെസ്കോ മുന്നോട്ടുവെക്കുന്നത് ഏതാണ്?',
    options: [
      'ബഹുഭാഷാപരതയും സാംസ്കാരിക വൈവിധ്യവും പ്രോത്സാഹിപ്പിക്കുക',
      'മറ്റു ഭാഷകളെ പൂർണ്ണമായി ഒഴിവാക്കുക',
      'സാഹിത്യത്തെ ശാസ്ത്രത്തിൽ നിന്ന് വേർതിരിക്കുക',
      'പ്രാദേശിക ഭാഷാ പഠനം നിർത്തലാക്കുക'
    ],
    answer: 0
  },
  {
    question: 'നവോത്ഥാന കാലഘട്ടത്തിൽ യൂറോപ്പിലേക്ക് ഏത് പ്രാചീന ശാസ്ത്ര-തത്ത്വചിന്താ പാരമ്പര്യങ്ങളുടെ വ്യാപനത്തിന് അറബി ഭാഷ നിർണ്ണായക പങ്കുവഹിച്ചു?',
    options: [
      'ഗ്രീക്ക്, റോമൻ ശാസ്ത്രങ്ങളും തത്ത്വചിന്തകളും',
      'മായൻ ജ്യോതിശാസ്ത്രവും കലണ്ടറും',
      'ഇൻക വാസ്തുവിദ്യയും കൃഷിയും',
      'അമേരിക്കൻ തദ്ദേശീയ ഇതിഹാസങ്ങളും'
    ],
    answer: 0
  },
  {
    question: 'യുനെസ്കോയുടെ മെമ്മറി ഓഫ് ദി വേൾഡ് പ്രോഗ്രാമിന്റെ ഭാഗമായി രേഖപ്പെടുത്തിയിട്ടുള്ള അറബി ഭാഷാ രേഖകളിൽ ഏത് ശാസ്ത്ര ശാഖകളുമായി ബന്ധപ്പെട്ട കൃതികളാണ് ഉൾപ്പെടുന്നത്?',
    options: [
      'ഗണിതം, ജ്യോതിശാസ്ത്രം, വൈദ്യശാസ്ത്രം, ഭൂമിശാസ്ത്രം',
      'ആണവ ഭൗതികശാസ്ത്രം, ക്വാണ്ടം കമ്പ്യൂട്ടിംഗ്',
      'ജനിതക എഞ്ചിനീയറിംഗ്, റോബോട്ടിക്സ്',
      'ബഹിരാകാശ റോക്കറ്റ് നിർമ്മാണം'
    ],
    answer: 0
  },
  {
    question: 'അൽ-അന്തലൂസിൽ പ്രവർത്തിച്ചിരുന്ന അൽ-സഹ്റാവി ഏത് രംഗത്തെ സംഭാവനകളാലാണ് പ്രശസ്തനായത്?',
    options: [
      'ശസ്ത്രക്രിയയും വൈദ്യശാസ്ത്ര വിജ്ഞാനകോശവും',
      'നാടക രചനയും സംഗീതവും',
      'കപ്പൽ നിർമ്മാണവും നാവിക നിയമങ്ങളും',
      'ധനകാര്യ ബാങ്കിംഗ് സംവിധാനവും'
    ],
    answer: 0
  },
  {
    question: 'ലോക അറബി ഭാഷാ ദിനത്തോടനുബന്ധിച്ച് യുനെസ്കോയുടെ പ്രധാന ആഘോഷ പരിപാടികൾ സാധാരണയായി എവിടെയാണ് സംഘടിപ്പിക്കുന്നത്?',
    options: [
      'പാരീസിലെ യുനെസ്കോ ആസ്ഥാനത്ത്',
      'ലണ്ടനിലെ ബ്രിട്ടീഷ് മ്യൂസിയത്തിൽ',
      'ടോക്കിയോയിലെ ദേശീയ ലൈബ്രറിയിൽ',
      'കാൻബറയിലെ പാർലമെന്റ് ഹൗസിൽ'
    ],
    answer: 0
  },
  {
    question: 'ഏത് സമുദ്ര-കര വ്യാപാര പാതകളിലൂടെയാണ് അറബി ഭാഷയും സംസ്കാരവും വിവിധ ജനവിഭാഗങ്ങളിലേക്ക് ആശയവിനിമയ മാധ്യമമായി വർത്തിച്ചത്?',
    options: [
      'സിൽക്ക് റോഡുകൾ, ഇന്ത്യൻ തീരം മുതൽ ആഫ്രിക്കൻ കൊമ്പ് വരെ',
      'ആർട്ടിക് സമുദ്ര പാതകൾ മാത്രം',
      'അറ്റ്ലാന്റിക് മഹാസമുദ്രത്തിലെ ധ്രുവപ്പാതകൾ',
      'പസഫിക് ദ്വീപുകളിലെ ഒറ്റപ്പെട്ട പാതകൾ'
    ],
    answer: 0
  },
  {
    question: 'അറബി ഭാഷ ഏത് ഭൂഖണ്ഡങ്ങളിലെ സംസ്കാരങ്ങളുമായാണ് ചരിത്രപരമായി വിപുലമായ സമ്പർക്കം പുലർത്തിയിട്ടുള്ളത്?',
    options: [
      'ഏഷ്യ, ആഫ്രിക്ക, യൂറോപ്പ്',
      'അന്റാർട്ടിക്ക, ഓസ്ട്രേലിയ മാത്രം',
      'വടക്കേ അമേരിക്ക, തെക്കേ അമേരിക്ക മാത്രം',
      'ഓഷ്യാനിയ മാത്രം'
    ],
    answer: 0
  },
  {
    question: 'അറബി ഭാഷയുടെ രേഖാമൂലമുള്ള പാരമ്പര്യത്തിന് ഏകദേശം എത്ര വർഷത്തെ പഴക്കമുണ്ടെന്നാണ് ചൂണ്ടിക്കാണിക്കപ്പെടുന്നത്?',
    options: [
      '200 വർഷത്തിലധികം',
      '500 വർഷത്തിലധികം',
      '1,500 വർഷത്തിലധികം',
      '5,000 വർഷത്തിലധികം'
    ],
    answer: 2
  },
  {
    question: 'ഐക്യരാഷ്ട്രസഭയിൽ ആറ് ഔദ്യോഗിക ഭാഷകളെ എങ്ങനെയാണ് സമീപിക്കേണ്ടതെന്നാണ് ദിനാചരണ സന്ദേശത്തിൽ ഊന്നിപ്പറയുന്നത്?',
    options: [
      'തുല്യ പ്രാധാന്യത്തോടെ കണ്ട് ഉപയോഗം പ്രോത്സാഹിപ്പിക്കുക',
      'സാമ്പത്തിക ശേഷി അനുസരിച്ച് മുൻഗണന നൽകുക',
      'ഭൂമിശാസ്ത്രപരമായ വലിപ്പം അനുസരിച്ച് തരംതിരിക്കുക',
      'ഓരോ വർഷവും ഓരോ ഭാഷ മാത്രം ഉപയോഗിക്കുക'
    ],
    answer: 0
  },
  {
    question: 'യുനെസ്കോയുടെ മെമ്മറി ഓഫ് ദി വേൾഡ് രജിസ്റ്ററിൽ അറബി ഭാഷാ പൈതൃക രേഖകളുടെ പ്രാതിനിധ്യം വർദ്ധിപ്പിക്കേണ്ടതിന്റെ ആവശ്യകത എന്തിനാണ് ചൂണ്ടിക്കാണിക്കപ്പെടുന്നത്?',
    options: [
      'ലോകത്തിന്റെ രേഖാപരമായ ഓർമ്മയിലും വിജ്ഞാന ചരിത്രത്തിലും അറബി കൃതികളുടെ പങ്ക് സംരക്ഷിക്കാൻ',
      'പഴയ പേപ്പറുകൾ നശിപ്പിച്ച് ഡിജിറ്റൽ രേഖകൾ മാത്രമാക്കാൻ',
      'വിവർത്തന പ്രവർത്തനങ്ങൾ പൂർണ്ണമായി നിർത്താൻ',
      'അച്ചടി മാധ്യമങ്ങൾ ഒഴിവാക്കാൻ'
    ],
    answer: 0
  },

  // HARD QUESTIONS

  {
    question: 'ജ്യോതിശാസ്ത്ര ചിന്ത, ഗ്രഹചലനം, ഭൂമിയുടെ അളവുകൾ, സമയ-സ്ഥല അളവുകൾ എന്നിവ വിശദീകരിക്കുന്ന കൃതിയായി യുനെസ്കോയുടെ മെമ്മറി ഓഫ് ദി വേൾഡ് രജിസ്റ്ററിൽ ചേർക്കപ്പെട്ട രേഖ ഏതാണ്?',
    options: [
      'ഇത്ഹാഫ് അൽ-മഹ്ബൂബ്',
      'കിതാബ് അൽ-മനാസിർ',
      'അൽ-മുഖദ്ദിമ',
      'കിതാബ് അൽ-ഖാനൂൻ'
    ],
    answer: 0
  },
  {
    question: 'ഐക്യരാഷ്ട്രസഭയുടെ ഏത് പ്രമേയത്തിലൂടെയാണ് അറബിയെ യു.എൻ പൊതുസഭയുടെ ഔദ്യോഗിക ഭാഷയായി അംഗീകരിച്ചത്?',
    options: [
      'പ്രമേയം 3190 (XXVIII)',
      'പ്രമേയം 217A (III)',
      'പ്രമേയം 181 (II)',
      'പ്രമേയം 242'
    ],
    answer: 0
  }
];

function App() {

  // PAGE STATES
  const [showForm, setShowForm] = useState(false);
  const [results, setResults] = useState([]);
  const [searchTerm, setSearchTerm] = useState("");
  const [sortOrder, setSortOrder] = useState("default");
  const [minScore, setMinScore] = useState(0);
  const [maxScore, setMaxScore] = useState(20);
  const [showAdmin, setShowAdmin] = useState(false);
  const [isSaving, setIsSaving] = useState(false);

  // ADMIN STATES
  const [adminEmail, setAdminEmail] = useState('');
  const [adminPassword, setAdminPassword] = useState('');
  const [adminUser, setAdminUser] = useState(null);
  const [resultSaved, setResultSaved] = useState(false);
  // QUIZ STATES
  const [started, setStarted] = useState(false);
  const [registered, setRegistered] = useState(false);
  const [timeLeft, setTimeLeft] = useState(20 * 60);
  const [current, setCurrent] = useState(0);
  const [selected, setSelected] = useState(null);
  const [score, setScore] = useState(0);
  const [finalScore, setFinalScore] = useState(0);

  // CANDIDATE DETAILS
  const [candidate, setCandidate] = useState({
    name: '',
    email: '',
    phone: '',
    address: ''
  });

  // FETCH ADMIN RESULTS
  useEffect(() => {
    const fetchResults = async () => {
      if (!adminUser) return;

      try {
        const snapshot = await getDocs(
          collection(db, "quizResults")
        );

        const data = snapshot.docs.map((doc) => ({
          id: doc.id,
          ...doc.data()
        }));

        setResults(data);

      } catch (error) {
        console.error("Error fetching results:", error);
      }
    };

    fetchResults();
  }, [adminUser]);

  // SAVE RESULT TO FIRESTORE
  const filteredResults = results.filter((result) => {
  const search = searchTerm.toLowerCase().trim();

  return (
    (result.name || "").toLowerCase().includes(search) ||
    (result.email || "").toLowerCase().includes(search) ||
    (result.phone || "").toLowerCase().includes(search) ||
    (result.address || "").toLowerCase().includes(search)
   );
   });

    const sortedResults = [...filteredResults].sort((a, b) => {
  if (sortOrder === "high") {
    return Number(b.score) - Number(a.score);
  }

  if (sortOrder === "low") {
    return Number(a.score) - Number(b.score);
  }

  return 0;
});


const saveResult = async (result) => {
  if (resultSaved) return;

  try {
    setResultSaved(true);

    await addDoc(collection(db, 'quizResults'), {
      name: candidate.name,
      email: candidate.email,
      phone: candidate.phone,
      address: candidate.address,
      score: result,
      totalQuestions: 20,
      submittedAt: serverTimestamp()
    });

    console.log('Result saved successfully');

  } catch (error) {
    setResultSaved(false);
    console.error('Error saving result:', error);
    throw error;
  }
};

    const handleDelete = async (id) => {
  const confirmDelete = window.confirm(
    "Are you sure you want to delete this candidate's result?"
  );

  if (!confirmDelete) {
    return;
  }

  try {
    console.log("Logged-in UID:", auth.currentUser?.uid);
    console.log("Admin UID:", "XZnBlrAkO6hrFRQISmqMHDEMRSp2");
    await deleteDoc(doc(db, "quizResults", id));

    setResults((previousResults) =>
      previousResults.filter((result) => result.id !== id)
    );

    alert("Candidate result deleted successfully!");

  } catch (error) {
    console.error("Error deleting result:", error);
    alert("Failed to delete candidate result.");
  }
};

const handleExportExcel = () => {
  if (results.length === 0) {
    alert("No candidate results to export!");
    return;
  }

  const excelData = results.map((result, index) => ({
    "Sl No": index + 1,
    "Name": result.name,
    "Email": result.email,
    "Mobile": result.phone,
    "Address": result.address,
    "Score": result.score,
    "Total Questions": result.totalQuestions,
    "Submission Date": result.submittedAt?.toDate
      ? result.submittedAt.toDate().toLocaleString()
      : ""
  }));

  const worksheet = XLSX.utils.json_to_sheet(excelData);
  worksheet["!cols"] = [
  { wch: 10 }, // Sl No
  { wch: 20 }, // Name
  { wch: 30 }, // Email
  { wch: 18 }, // Mobile
  { wch: 50 }, // Address
  { wch: 12 }, // Score
  { wch: 20 }, // Total Questions
  { wch: 25 }  // Submission Date
];
  const workbook = XLSX.utils.book_new();

  XLSX.utils.book_append_sheet(
    workbook,
    worksheet,
    "Quiz Results"
  );

  XLSX.writeFile(workbook, "QUIZ_MASTER_Results.xlsx");
};
   

  // ADMIN LOGIN
  const handleAdminLogin = async (email, password) => {
  try {
    const result = await signInWithEmailAndPassword(
      auth,
      email.trim(),
      password
    );

    setAdminUser(result.user);
    alert("Admin Login Successful!");
    setAdminPassword("");
    
  } catch (error) {
    console.error("Login Error:", error);
    alert("Admin Login Failed: " + error.message);
  }
  };

  // CANDIDATE INPUT HANDLING
  function handleChange(e) {
    setCandidate({
      ...candidate,
      [e.target.name]: e.target.value
    });
  }

  // REGISTRATION
  
function handleSubmit(e) {
  e.preventDefault();

  setResultSaved(false);
  setStarted(true);
}


  // NEXT QUESTION
  
async function nextQuestion() {
  if (selected === null || isSaving) return;

  const result =
    score + (selected === questions[current].answer ? 1 : 0);

  if (current < questions.length - 1) {
    setScore(result);
    setCurrent(current + 1);
    setSelected(null);
  } else {
    setFinalScore(result);
    setIsSaving(true);

    try {
      await saveResult(result);
      setRegistered(true);
    } catch (error) {
      alert('Could not save your result. Please try again.');
    } finally {
      setIsSaving(false);
    }
  }
}


  // TIMER
  useEffect(() => {
    if (!started || registered || timeLeft === 0) return;

    const timer = setTimeout(() => {
      setTimeLeft(previous => previous - 1);
    }, 1000);

    return () => clearTimeout(timer);

  }, [started, registered, timeLeft]);

  // FINISH WHEN TIME ENDS
  useEffect(() => {
    if (!started || registered || timeLeft !== 0) return;

    let cancelled = false;

    async function finishByTimeout() {
      try {
        await saveResult(score);
      } catch (error) {
        console.error('Could not save timed-out result:', error);
      }

      if (!cancelled) {
        setFinalScore(score);
        setRegistered(true);
      }
    }

    finishByTimeout();

    return () => {
      cancelled = true;
    };

  }, [timeLeft]);

  return (
    <div className="app">

      {/* NAVBAR */}
      <nav className="navbar">
        <h2>QUIZ MASTER</h2>
        <span>Online Quiz Platform</span>

            {!adminUser && !showAdmin && (
            <button
              type="button"
              className="admin-login-btn"
              onClick={() => setShowAdmin(true)}
            >
              Admin Login
            </button>
          )}
      </nav>

      {/* ADMIN LOGIN PAGE */}
      
{showAdmin ? (

  adminUser ? (

    // ADMIN DASHBOARD
    <main className="admin-dashboard">

      <h1>Admin Dashboard</h1>

      <p>Welcome, Admin!</p>

      <h2>Quiz Results</h2>
       
        <div className="search-container">
  <input
    type="text"
    placeholder="Search by Name, Mobile, Email or Address..."
    value={searchTerm}
    onChange={(e) => setSearchTerm(e.target.value)}
     />
    </div>

    <div className="sort-container">
      {sortOrder === "custom" && (
  <div className="custom-score-inputs">

    <input
      type="number"
      min="0"
      max="20"
      placeholder="Min Score"
      value={minScore}
      onChange={(e) => setMinScore(Number(e.target.value))}
    />

    <input
      type="number"
      min="0"
      max="20"
      placeholder="Max Score"
      value={maxScore}
      onChange={(e) => setMaxScore(Number(e.target.value))}
    />

  </div>
)}
  <label>Sort by Score:</label>

  <select
    value={sortOrder}
    onChange={(e) => setSortOrder(e.target.value)}
  >
    <option value="default">Default Order</option>
    <option value="high">Highest Score First</option>
    <option value="low">Lowest Score First</option>
    <option value="custom">Custom Score Range</option>
  </select>
</div>

<button
  type="button"
  className="export-btn"
  onClick={handleExportExcel}
>
  📥 Download Excel
</button>
      <div className="dashboard-stats">

  <div className="total-candidates">
    <h3>Total Candidates</h3>
    <p>{results.length}</p>
  </div>

  <div className="average-score">
    <h3>Average Score</h3>
    <p>
      {results.length === 0
        ? 0
        : (
            results.reduce(
              (total, result) => total + Number(result.score || 0),
              0
            ) / results.length
          ).toFixed(1)}
      <span> / 20</span>
    </p>
  </div>

  <div className="highest-score">
    <h3>Highest Score</h3>
    <p>
      {results.length === 0
        ? 0
        : Math.max(
            ...results.map((result) =>
              Number(result.score || 0)
            )
          )}
      <span> / 20</span>
    </p>
  </div>

</div>
      
<h3>Candidate Details</h3>

{filteredResults.length === 0 ? (
  <p>No quiz results found.</p>
) : (
  <div className="results-table-container">
    <table>
      <thead>
        <tr>
          <th>Name</th>
          <th>Email</th>
          <th>Phone</th>
          <th>Address</th>
          <th>Score</th>
          <th>Action</th>
        </tr>
      </thead>

      <tbody>
        {sortedResults.map((result) => (
          <tr key={result.id}>
            <td>{result.name}</td>
            <td>{result.email}</td>
            <td>{result.phone}</td>
            <td>{result.address}</td>
            <td>{result.score} / 20</td>
            <td>
              <button
                type="button"
                className="delete-btn"
                onClick={() => handleDelete(result.id)}
              >
                Delete
              </button>
            </td>
          </tr>
        ))}
      </tbody>
    </table>
  </div>
)}

     

      <button
        type="button"
        onClick={() => setAdminUser(null)}
      >
        Logout
      </button>

    </main>

  ) : (

    // ADMIN LOGIN
    <main className="admin-login">

      <h2>Admin Login</h2>

      <input
        type="email"
        placeholder="Admin Email"
        value={adminEmail}
        onChange={(e) => setAdminEmail(e.target.value)}
      />

      <input
        type="password"
        placeholder="Admin Password"
        value={adminPassword}
        onChange={(e) => setAdminPassword(e.target.value)}
      />

      <button
        type="button"
        onClick={() => handleAdminLogin(adminEmail.trim(), adminPassword)}
      >
        Login
      </button>
       
          

      <button
        type="button"
        onClick={() => setShowAdmin(false)}
      >
        Back
      </button>

    </main>

  )

) : !showForm ? (

        // HOME PAGE
        <main className="hero">

          <p className="tag">WELCOME TO QUIZ MASTER</p>

          <h1>
            Test Your Knowledge.
            <br />
            <span>Challenge Yourself.</span>
          </h1>

          <p className="description">
            Enter your details and get ready to test your knowledge.
          </p>

          <button
            type="button"
            onClick={() => setShowForm(true)}
          >
            Get Started
          </button>

        </main>

      ) : !started ? (

        // CANDIDATE REGISTRATION
        <main className="form-container">

          <h1>Candidate Registration</h1>

          <p className="description">
            Enter your details to start the quiz.
          </p>

          <form className="register-form" onSubmit={handleSubmit}>

            <label>Full Name</label>
            <input
              name="name"
              value={candidate.name}
              onChange={handleChange}
              placeholder="Full Name"
              required
            />

            <label>Email Address</label>
            <input
              name="email"
              type="email"
              value={candidate.email}
              onChange={handleChange}
              placeholder="Email Address"
              required
            />

            <label>Phone Number</label>
            <input
              name="phone"
              type="tel"
              value={candidate.phone}
              onChange={handleChange}
              placeholder="Phone Number"
              required
            />

            <label>Address / Place</label>
            <input
              name="address"
              value={candidate.address}
              onChange={handleChange}
              placeholder="Your address"
              required
            />

            <button type="submit">
              Register & Start Quiz
            </button>

          </form>

        </main>

      ) : registered ? (

        // THANK YOU PAGE
        <main className="form-container result-page">

          <div className="result-trophy">🏆</div>

          <h1>Quiz Completed!</h1>

          <h2>Thank You, {candidate.name}!</h2>

          <p>
            Your responses have been submitted successfully.
          </p>

          <p>
            Thank you for participating in QUIZ MASTER.
          </p>

        <button
          type="button"
          onClick={() => {
            setRegistered(false);
            setStarted(false);
            setShowForm(false);
            setCandidate({
              name: '',
              email: '',
              phone: '',
              address: ''
            });
            setCurrent(0);
            setSelected(null);
            setScore(0);
            setFinalScore(0);
            setTimeLeft(20 * 60);
            setResultSaved(false);
          }}
        >
          Back to Home
        </button>

        </main>

      ) : (

        // QUIZ PAGE
        <main className="form-container">

          <p className="tag">
            QUESTION {current + 1} OF {questions.length}
          </p>

          <p className="quiz-timer">
            Time Left: {Math.floor(timeLeft / 60)}:
            {String(timeLeft % 60).padStart(2, '0')}
          </p>

          <h1>{questions[current].question}</h1>

          <div className="register-form">

            {questions[current].options.map((option, index) => (

              <button
                type="button"
                key={index}
                className="option-button"
                style={{
                  background: selected === index ? '#0369a1' : '#080f1e',
                  color: 'white',
                  border: '1px solid #34445e',
                  padding: '15px',
                  textAlign: 'left',
                  cursor: 'pointer'
                }}
                onClick={() => setSelected(index)}
              >
                {option}
              </button>

            ))}

          </div>

          <button
            type="button"
            className="quiz-action-button"
            onClick={nextQuestion}
            disabled={selected === null || isSaving}
           >
            {isSaving
              ? "Submitting Result..."
              : current === questions.length - 1
                ? "Finish Quiz"
                : "Next Question"}
          </button>

        </main>

      )}

      <footer>
        © 2026 QUIZ MASTER. All Rights Reserved.
      </footer>

    </div>
  );
}

export default App;
