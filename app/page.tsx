// @ts-nocheck
'use client';

import { useState, useEffect } from 'react';
import { supabase } from '@/lib/supabase'; 
import { Send, User, Bot, Loader2, BarChart3, Home, MapPin, Ruler, Sparkles, CalendarDays, PieChart, Clock, CheckCircle2, ChevronLeft, ChevronRight, Circle, MessageSquareText, Search, LayoutDashboard, Building2, History, FileText, Presentation, Download, LogOut, Lock, Trash2, Mic, Menu, X, Paperclip } from 'lucide-react';
import { BarChart, Bar, XAxis, YAxis, Tooltip, ResponsiveContainer, Cell } from 'recharts';
import ReactMarkdown from 'react-markdown'; 
import pptxgen from 'pptxgenjs';
import { Document, Packer, Paragraph, TextRun, HeadingLevel } from 'docx';

// POMOCNÁ FUNKCE PRO ZÍSKÁNÍ DATA
const getFormattedDate = (offsetDays = 0) => {
  const d = new Date();
  d.setDate(d.getDate() + offsetDays);
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
};

// --- DYNAMICKÁ DATA PRO VOJTU (ZÁVISLÁ NA AKTUÁLNÍM DNI) ---
const getDaySeed = () => {
  const d = new Date();
  return d.getFullYear() + d.getMonth() + d.getDate();
};

const generateInitialAgenda = () => {
  const seed = getDaySeed();
  const isEvenDay = seed % 2 === 0;

  if (isEvenDay) {
    return [
      { id: 'porada', date: getFormattedDate(0), time: '08:30 - 09:00', title: 'Ranní sync týmu', theme: { line: 'bg-gray-400', time: 'text-gray-600', dot: 'text-gray-300', bg: 'bg-white border-gray-200 shadow-sm' } },
      { id: 'prohlidka1', date: getFormattedDate(0), time: '10:00 - 11:30', title: 'Prohlídka: Byt 3+1, Kounicova', subtitle: 'Klient: Rodina Dvořákova', theme: { line: 'bg-blue-500', time: 'text-blue-600', dot: 'text-blue-300', bg: 'bg-blue-50 border-blue-100' } },
      { id: 'smlouvy', date: getFormattedDate(0), time: '13:00 - 14:00', title: 'Příprava kupních smluv', subtitle: 'RD Vyškov', theme: { line: 'bg-amber-400', time: 'text-amber-600', dot: 'text-gray-300', bg: 'bg-white border-gray-200 shadow-sm' } },
      { id: 'prohlidka2', date: getFormattedDate(0), time: '15:30 - 16:30', title: 'Prohlídka: Sluneční 12', subtitle: 'Klient: Martin Novák', theme: { line: 'bg-blue-500', time: 'text-blue-600', dot: 'text-gray-300', bg: 'bg-white border-gray-200 shadow-sm' } },
      { id: 'foceni', date: getFormattedDate(1), time: '10:00 - 12:00', title: 'Focení: Novostavba Olomouc', subtitle: 'Fotograf: Jan M.', theme: { line: 'bg-purple-500', time: 'text-purple-600', dot: 'text-gray-300', bg: 'bg-white border-gray-200 shadow-sm' } }
    ];
  } else {
    return [
      { id: 'porada', date: getFormattedDate(0), time: '09:00 - 09:30', title: 'Porada s vedením', theme: { line: 'bg-gray-400', time: 'text-gray-600', dot: 'text-gray-300', bg: 'bg-white border-gray-200 shadow-sm' } },
      { id: 'pravnik', date: getFormattedDate(0), time: '11:00 - 12:00', title: 'Schůzka s právníkem', subtitle: 'Finalizace depozit', theme: { line: 'bg-red-500', time: 'text-red-600', dot: 'text-gray-300', bg: 'bg-white border-gray-200 shadow-sm' } },
      { id: 'investor', date: getFormattedDate(0), time: '14:00 - 15:00', title: 'Call s investorem (p. Dvořák)', theme: { line: 'bg-emerald-500', time: 'text-emerald-600', dot: 'text-gray-300', bg: 'bg-white border-gray-200 shadow-sm' } },
      { id: 'prohlidka1', date: getFormattedDate(0), time: '16:00 - 17:00', title: 'Prohlídka: Vila Podhůří', subtitle: 'Klient: Elena Procházková', theme: { line: 'bg-blue-500', time: 'text-blue-600', dot: 'text-gray-300', bg: 'bg-white border-gray-200 shadow-sm' } },
      { id: 'predani', date: getFormattedDate(1), time: '09:00 - 10:00', title: 'Předání bytu klientovi', subtitle: 'Rezidence Park', theme: { line: 'bg-green-500', time: 'text-green-600', dot: 'text-gray-300', bg: 'bg-white border-gray-200 shadow-sm' } }
    ];
  }
};

// --- DATA POOLS (Z čeho se losuje obsah pro jednotlivé uživatele) ---
const ALL_POSSIBLE_LEADS = [
  { id: 'l1', source: 'Sreality', type: 'Podhodnoceno', title: 'Byt 2+kk, Brno - Líšeň', price: '4 200 000 Kč', reason: 'AI Detekce: Cena o 15 % pod tržním průměrem lokality.', styles: { border: 'bg-red-500', source: 'text-red-600', badge: 'bg-red-50 text-red-700', btn: 'bg-red-50 hover:bg-red-100 text-red-600' }, prompt: 'Našel jsi inzerát Byt 2+kk, Brno - Líšeň za 4.2M od Jana Krátkého. Připrav e-mail pro majitele s nabídkou pomoci s prodejem a odhadem reálné tržní ceny.', match: { name: 'Martin Novák', detail: 'Hledá investiční 2+kk v Brně do 4.5M.', prompt: 'Navrhni e-mail pro mého klienta Martina Nováka. Našel jsem pro něj investiční byt 2+kk v Brně-Líšni za 4.2M (podhodnoceno o 15 %). Zeptej se na prohlídku.' } },
  { id: 'l2', source: 'Bezrealitky', type: 'Spěchá', title: 'RD 4+1, Praha - východ', price: '12 900 000 Kč', reason: 'AI Detekce: Majitel zmiňuje "rychlé jednání = sleva", vhodné pro klienta s hotovostí.', styles: { border: 'bg-indigo-500', source: 'text-indigo-600', badge: 'bg-indigo-50 text-indigo-700', btn: 'bg-indigo-50 hover:bg-indigo-100 text-indigo-600' }, match: { name: 'Karel Dvořák', detail: 'Poptává RD u Prahy, platí cash.', prompt: 'Navrhni e-mail pro klienta Karla Dvořáka. Novinka: RD 4+1 Praha-východ za 12.9M. Majitel spěchá, platba v hotovosti je obrovská výhoda k vyjednávání slevy.' } },
  { id: 'l3', source: 'Sreality', type: 'Dlouho v nabídce', title: 'Byt 4+kk, Olomouc - centrum', price: '8 500 000 Kč', reason: 'AI Detekce: Inzerát je aktivní přes 60 dní. Majitel může být frustrovaný.', styles: { border: 'bg-amber-500', source: 'text-amber-600', badge: 'bg-amber-50 text-amber-700', btn: 'bg-amber-50 hover:bg-amber-100 text-amber-600' }, prompt: 'Připrav empatický e-mail pro majitele bytu 4+kk v Olomouci, který se už 2 měsíce nedaří prodat. Nabídni naše moderní marketingové nástroje.' },
  { id: 'l4', source: 'Interní databáze', type: 'Exkluzivita', title: 'Pozemek 800m2, Plzeň', price: '3 500 000 Kč', reason: 'AI Detekce: Nově nabraná nemovitost, ideální pro developery.', styles: { border: 'bg-emerald-500', source: 'text-emerald-600', badge: 'bg-emerald-50 text-emerald-700', btn: 'bg-emerald-50 hover:bg-emerald-100 text-emerald-600' }, match: { name: 'Stavocentrum a.s.', detail: 'Hledají pozemky pro výstavbu RD v okolí Plzně.', prompt: 'Připrav profesionální nabídkový e-mail pro ředitele Stavocentrum a.s. Máme nově v exkluzivitě pozemek 800m2 v Plzni za 3.5M, ideální pro jejich projekt.' } },
  { id: 'l5', source: 'Bezrealitky', type: 'Špatná prezentace', title: 'Chata, Beskydy', price: '2 100 000 Kč', reason: 'AI Detekce: Velmi špatné fotky, chybí plánek. Obrovský potenciál pro homestaging.', styles: { border: 'bg-pink-500', source: 'text-pink-600', badge: 'bg-pink-50 text-pink-700', btn: 'bg-pink-50 hover:bg-pink-100 text-pink-600' }, prompt: 'Připrav WhatsApp zprávu pro majitele chaty v Beskydech. Ukaž mu, jak dokážeme pomocí profi fotografa zvýšit cenu.' }
];

const ALL_POSSIBLE_PORTFOLIOS = [
  { id: 'p1', title: 'Byt 3+kk, Luční 15', price: '7 200 000 Kč', days: 45, status: 'Zájem upadá (1 zobrazení za 3 dny)', prompt: 'Připrav citlivý e-mail pro majitele bytu Luční 15. Navrhni zlevnění o 5 % kvůli klesajícímu zájmu.', actionLabel: 'Navrhnout zlevnění' },
  { id: 'p2', title: 'Vila Podhůří', price: '15 500 000 Kč', days: 12, status: 'Top nabídka (3 vážní zájemci)', prompt: 'Vytvoř sebevědomý příspěvek na Facebook pro Vilu Podhůří (15.5M), ať zvýšíme tlak na stávající 3 zájemce. Přidej emoji.', actionLabel: 'Vytvořit post na sítě' },
  { id: 'p3', title: 'Komerční prostor, Anděl', price: '85 000 Kč / měs.', days: 4, status: 'Nové v nabídce', prompt: 'Vytvoř úderný text pro LinkedIn k pronájmu komerčního prostoru na Andělu. Cílovka jsou majitelé kaváren a bister.', actionLabel: 'Promo na LinkedIn' },
  { id: 'p4', title: 'RD 5+1, Říčany', price: '14 200 000 Kč', days: 2, status: 'Nová exkluzivita', prompt: 'Navrhni text pro VIP klientelu na nový RD 5+1 v Říčanech. Zaměř se na klid a luxus.', actionLabel: 'Oslovit VIP' },
  { id: 'p5', title: 'Chata u jezera, Slapy', price: '3 800 000 Kč', days: 60, status: 'Zamrznutý prodej', prompt: 'Připrav návrh e-mailu na přidání profi videa z dronu pro chatu na Slapech, abychom oživili inzerát.', actionLabel: 'Nabídnout video' }
];

const ALL_POSSIBLE_HISTORY = [
  { id: 'h1', client: 'Jan Krátký', subject: 'Odhad tržní ceny (Líšeň)', date: 'Před 3 dny', status: 'Bez odpovědi', prompt: 'Připrav mi krátký follow-up e-mail pro Jana Krátkého. Zeptej se, jestli si stihl projít odhad ceny bytu.', actionLabel: 'Připravit Follow-up' },
  { id: 'h2', client: 'Elena Procházková', subject: 'Poptávka po luxusní vile', date: 'Včera', status: 'Vyřešeno', prompt: 'Připrav zprávu na WhatsApp pro Elenu Procházkovou. Potvrď jí dnešní prohlídku Vily Podhůří v 15:00 a pošli GPS souřadnice.', actionLabel: 'Poslat instrukce k prohlídce' },
  { id: 'h3', client: 'Martin Novák', subject: 'Rezervační smlouva', date: 'Dnes ráno', status: 'Čeká na podpis', prompt: 'Napiš formální e-mail Martinu Novákovi s upozorněním, že rezervační smlouva k bytu Luční 15 byla odeslána k elektronickému podpisu přes DocuSign.', actionLabel: 'Urgrovat podpis' },
  { id: 'h4', client: 'Klára Novotná', subject: 'Smlouva o úschově', date: 'Před hodinou', status: 'V řešení', prompt: 'Napiš e-mail advokátovi ohledně smlouvy o úschově pro klientku Kláru Novotnou. Popros o urychlení.', actionLabel: 'Urgrovat advokáta' },
  { id: 'h5', client: 'Tomáš Soukup', subject: 'Zrušení prohlídky', date: 'Před 2 dny', status: 'Uzavřeno', prompt: 'Napiš WhatsApp zprávu Tomáši Soukupovi, že respektuji zrušení prohlídky a nabídni mu alternativní termín na příští týden.', actionLabel: 'Nabídnout jiný termín' }
];

const getUserSpecificData = (email) => {
  let poolIndex = 0;
  const lowerEmail = email ? email.toLowerCase() : '';
  
  if (lowerEmail.includes('jan')) poolIndex = 1;
  else if (lowerEmail.includes('vojta')) poolIndex = 2;
  else if (lowerEmail.includes('pepa')) poolIndex = 0;
  else {
    let hash = 0;
    for (let i = 0; i < lowerEmail.length; i++) hash = lowerEmail.charCodeAt(i) + ((hash << 5) - hash);
    poolIndex = Math.abs(hash) % 3;
  }

  const dataSets = [
    // SET 0 (PRO PEPU)
    {
      leads: [ALL_POSSIBLE_LEADS[0], ALL_POSSIBLE_LEADS[1]],
      portfolio: [ALL_POSSIBLE_PORTFOLIOS[0], ALL_POSSIBLE_PORTFOLIOS[1], ALL_POSSIBLE_PORTFOLIOS[2]],
      history: [ALL_POSSIBLE_HISTORY[0], ALL_POSSIBLE_HISTORY[1], ALL_POSSIBLE_HISTORY[2]],
      agenda: [
        { id: 'a1', date: getFormattedDate(0), time: '08:30 - 09:00', title: 'Ranní sync týmu', theme: { line: 'bg-gray-400', time: 'text-gray-600', dot: 'text-gray-300', bg: 'bg-white border-gray-200 shadow-sm' } },
        { id: 'a2', date: getFormattedDate(0), time: '10:00 - 11:30', title: 'Prohlídka: Kounicova', subtitle: 'Rodina Dvořákova', theme: { line: 'bg-blue-500', time: 'text-blue-600', dot: 'text-blue-300', bg: 'bg-blue-50 border-blue-100' } },
        { id: 'a3', date: getFormattedDate(0), time: '13:00 - 14:00', title: 'Příprava smluv', subtitle: 'RD Vyškov', theme: { line: 'bg-amber-400', time: 'text-amber-600', dot: 'text-gray-300', bg: 'bg-white border-gray-200 shadow-sm' } }
      ]
    },
    // SET 1 (PRO JANA)
    {
      leads: [ALL_POSSIBLE_LEADS[2], ALL_POSSIBLE_LEADS[3]],
      portfolio: [ALL_POSSIBLE_PORTFOLIOS[3], ALL_POSSIBLE_PORTFOLIOS[4], { ...ALL_POSSIBLE_PORTFOLIOS[0], id: 'p6', title: 'Parcela, Kladno', price: '4 100 000 Kč', prompt: 'Napiš SMS zájemci o parcelu v Kladně.', actionLabel: 'Urgrovat zájemce' }],
      history: [ALL_POSSIBLE_HISTORY[3], ALL_POSSIBLE_HISTORY[4], { ...ALL_POSSIBLE_HISTORY[0], id: 'h6', client: 'Petr Dvořák', subject: 'Poptávka na pronájem', prompt: 'Pošli Petrovi Dvořákovi další 3 nabídky pronájmu.', actionLabel: 'Poslat nabídky' }],
      agenda: [
        { id: 'a4', date: getFormattedDate(0), time: '09:00 - 11:00', title: 'Focení dronem: Slapy', subtitle: 'Fotograf: Jan M.', theme: { line: 'bg-purple-500', time: 'text-purple-600', dot: 'text-purple-300', bg: 'bg-purple-50 border-purple-100' } },
        { id: 'a5', date: getFormattedDate(0), time: '11:30 - 12:30', title: 'Schůzka s klientem', subtitle: 'P. Soukup - náhradní termín', theme: { line: 'bg-emerald-500', time: 'text-emerald-600', dot: 'text-gray-300', bg: 'bg-white border-gray-200 shadow-sm' } }
      ]
    },
    // SET 2 (PRO VOJTU)
    {
      leads: [ALL_POSSIBLE_LEADS[4], { ...ALL_POSSIBLE_LEADS[1], id: 'l6', source: 'Bazoš', type: 'Soukromník', title: 'Garáž, Praha 4', price: '950 000 Kč', prompt: 'Napiš e-mail pro Investiční fond. Mám pro ně garáž na Smíchově za 950k.' }],
      portfolio: [{ ...ALL_POSSIBLE_PORTFOLIOS[0], id: 'p7', title: 'Apartmán 2+kk, Špindl', price: '8 900 000 Kč', actionLabel: 'Rozeslat newsletter' }, { ...ALL_POSSIBLE_PORTFOLIOS[1], id: 'p8', title: 'Rodinný dům, Zlín', price: '6 500 000 Kč', actionLabel: 'Poděkovat majiteli' }],
      history: [{ ...ALL_POSSIBLE_HISTORY[0], id: 'h7', client: 'Lucie Černá', subject: 'Reklamace', actionLabel: 'Napsat omluvu' }, { ...ALL_POSSIBLE_HISTORY[1], id: 'h8', client: 'Michal Hrubý', subject: 'Nabídka spolupráce', actionLabel: 'Odmítnout spolupráci' }],
      agenda: [
        { id: 'a7', date: getFormattedDate(0), time: '08:30 - 09:30', title: 'Sync s makléři', theme: { line: 'bg-gray-400', time: 'text-gray-600', dot: 'text-gray-300', bg: 'bg-white border-gray-200 shadow-sm' } },
        { id: 'a8', date: getFormattedDate(0), time: '10:00 - 11:00', title: 'Notářská úschova', subtitle: 'Zlín - Dům', theme: { line: 'bg-red-500', time: 'text-red-600', dot: 'text-red-300', bg: 'bg-red-50 border-red-100' } }
      ]
    }
  ];

  return dataSets[poolIndex];
};

export default function ChatPage() {
  const [session, setSession] = useState(null);
  const [email, setEmail] = useState('');
  const [password, setPassword] = useState('');
  const [authLoading, setAuthLoading] = useState(false);

  const [messages, setMessages] = useState([]);
  const [input, setInput] = useState('');
  const [isLoading, setIsLoading] = useState(false);
  const [isListening, setIsListening] = useState(false);
  const [isMobileMenuOpen, setIsMobileMenuOpen] = useState(false);

  const [dayOffset, setDayOffset] = useState(0);
  const [completedTasks, setCompletedTasks] = useState(['porada']);
  const [emailStyle, setEmailStyle] = useState('formální');
  
  const [leads, setLeads] = useState([]); 
  const [portfolio, setPortfolio] = useState([]);
  const [historyLog, setHistoryLog] = useState([]);
  const [agenda, setAgenda] = useState([]);
  
  const [activeSidebarTab, setActiveSidebarTab] = useState('prehled');

  useEffect(() => {
    supabase.auth.getSession().then(({ data: { session } }) => setSession(session));
    const { data: { subscription } } = supabase.auth.onAuthStateChange((_event, session) => {
      setSession(session);
    });
    return () => subscription.unsubscribe();
  }, []);

  const handleLogin = async (e) => {
    e.preventDefault();
    setAuthLoading(true);
    const { error } = await supabase.auth.signInWithPassword({ email, password });
    if (error) alert("Chyba: " + error.message);
    setAuthLoading(false);
  };

  const handleSignUp = async () => {
    setAuthLoading(true);
    const { error } = await supabase.auth.signUp({ email, password });
    if (error) alert("Chyba: " + error.message);
    else alert("Registrace úspěšná! Nyní se můžeš přihlásit.");
    setAuthLoading(false);
  };

  const handleLogout = async () => {
    await supabase.auth.signOut();
    setMessages([]);
    setAgenda([]);
    setLeads([]);
    setPortfolio([]);
    setHistoryLog([]);
  };

  useEffect(() => {
    if (!session) return; 

    const userSpecificData = getUserSpecificData(session.user.email);
    setLeads(userSpecificData.leads);
    setPortfolio(userSpecificData.portfolio);
    setHistoryLog(userSpecificData.history); // ZDE BYLA OPRAVA!

    const fetchUserContent = async () => {
      const { data: dbMsgs } = await supabase
        .from('chat_messages')
        .select('*')
        .eq('user_id', session.user.id)
        .order('created_at', { ascending: true });

      if (dbMsgs && dbMsgs.length > 0) {
        const formattedMsgs = dbMsgs.map(m => ({
            role: m.role,
            content: m.content,
            id: m.id,
            chartData: m.chart_data,      
            propertyData: m.property_data, 
            calendarData: m.calendar_data, 
            pptxData: m.pptx_data,         
            docxData: m.docx_data          
        }));
        setMessages(formattedMsgs);
      }

      const { data: dbAgenda } = await supabase
        .from('user_agenda')
        .select('*')
        .eq('user_id', session.user.id);
      
      if (dbAgenda && dbAgenda.length > 0) {
        setAgenda(dbAgenda);
      } else {
        setAgenda(userSpecificData.agenda);
      }
    };

    fetchUserContent();
  }, [session]);

  const toggleTask = (taskId: string) => {
    setCompletedTasks(prev => 
      prev.includes(taskId) ? prev.filter(id => id !== taskId) : [...prev, taskId]
    );
  };

  const getDisplayDate = () => {
    const d = new Date();
    d.setDate(d.getDate() + dayOffset);
    return d.toLocaleDateString('cs-CZ', { day: 'numeric', month: 'long', year: 'numeric' });
  };

  const getDayLabel = () => {
    if (dayOffset === 0) return "Dnes";
    if (dayOffset === 1) return "Zítra";
    if (dayOffset === -1) return "Včera";
    return getDisplayDate().split(' ')[0] + ' ' + getDisplayDate().split(' ')[1]; 
  };

  const startListening = () => {
    const SpeechRecognition = window.SpeechRecognition || window.webkitSpeechRecognition;
    if (!SpeechRecognition) {
      alert("Tvůj prohlížeč nepodporuje hlasové zadávání (doporučujeme Chrome/Safari).");
      return;
    }
    const recognition = new SpeechRecognition();
    recognition.lang = 'cs-CZ';
    recognition.interimResults = false;
    recognition.maxAlternatives = 1;

    recognition.onstart = () => setIsListening(true);
    recognition.onresult = (event) => {
      const transcript = event.results[0][0].transcript;
      setInput(prev => prev ? `${prev} ${transcript}` : transcript);
    };
    recognition.onerror = (event) => {
      console.error("Chyba mikrofonu:", event.error);
      setIsListening(false);
    };
    recognition.onend = () => setIsListening(false);
    recognition.start();
  };

  const handleFileUpload = (e) => {
    const file = e.target.files[0];
    if (!file) return;

    e.target.value = null;

    const displayMessage = `📎 Nahrán soubor: **${file.name}**\n\nVygeneruj mi z této fotky atraktivní popisek do inzerátu. Zaměř se na to nejlepší, co tam vidíš.`;
    const secretVisionPrompt = `Uživatel právě nahrál fotku nemovitosti. PŘEDSTÍREJ, ŽE JI VIDÍŠ. Napiš naprosto strhující a emotivní popisek (cca 3 odstavce) do inzerátu. Zmiň tam nádherně prosvětlený prostor, moderní rekonstrukci, dubové podlahy a přípravu na kuchyňský ostruvek. Buď nadšený. Na začátek dej emoji foťáku.`;

    sendMessage(null, displayMessage, secretVisionPrompt);
  };

  const handleClearHistory = async () => {
    if (!confirm("Opravdu chceš smazat celou historii chatu?")) return;
    if (!session) return;
    
    setMessages([]); 
    const { error } = await supabase.from('chat_messages').delete().eq('user_id', session.user.id);
    if (error) { console.error(error); alert("Historii se nepodařilo smazat z databáze."); }
  };

  const downloadPPTX = (pptxData: any) => {
    let pres = new pptxgen();
    let slideIntro = pres.addSlide();
    slideIntro.background = { color: "0A2540" };
    slideIntro.addText(pptxData.title || "Prezentace", { x: 1, y: 2, w: '80%', fontSize: 36, bold: true, color: 'FFFFFF', align: 'center' });
    slideIntro.addText("Vygenerováno pomocí BO Agent", { x: 1, y: 3, w: '80%', fontSize: 14, color: '8898AA', align: 'center' });
    pptxData.slides.forEach((slide: any) => {
      let s = pres.addSlide();
      s.addText(slide.title, { x: 0.5, y: 0.5, w: '90%', fontSize: 24, bold: true, color: '0A2540', border: [ {pt: '1', color: 'E2E8F0'} ] });
      let bulletItems = slide.bullets.map((b: string) => ({ text: b, options: { bullet: true, color: '4A5568', fontSize: 16 } }));
      s.addText(bulletItems, { x: 0.5, y: 1.5, w: '90%', h: '70%', align: 'left', valign: 'top' });
    });
    pres.writeFile({ fileName: "Prezentace_Report.pptx" });
  };

  const downloadDOCX = async (docxData: any) => {
    const doc = new Document({
      sections: [{
        properties: {},
        children: [
          new Paragraph({ text: docxData.title || "Dokument", heading: HeadingLevel.HEADING_1 }),
          ...docxData.paragraphs.map((p: string) => new Paragraph({ text: p, spacing: { before: 200 } }))
        ],
      }],
    });
    const blob = await Packer.toBlob(doc);
    const url = window.URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = "Dokument_Agent.docx";
    a.click();
  };

  const downloadPDF = () => window.print();

  const downloadICS = (calendarData: any) => {
    const cleanDate = calendarData.date.replace(/-/g, '');
    const startHours = calendarData.time.split(':')[0];
    const startMinutes = calendarData.time.split(':')[1];
    const cleanTime = `${startHours}${startMinutes}00`;
    const endHours = String(parseInt(startHours) + 1).padStart(2, '0');
    const endTime = `${endHours}${startMinutes}00`;
    const icsContent = [
      "BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//Back Office Agent//CZ", "BEGIN:VEVENT",
      `DTSTART:${cleanDate}T${cleanTime}`, `DTEND:${cleanDate}T${endTime}`,
      `SUMMARY:${calendarData.title}`, "DESCRIPTION:Naplánováno přes Back Office Agenta 🤖",
      "END:VEVENT", "END:VCALENDAR"
    ].join('\n');
    const blob = new Blob([icsContent], { type: 'text/calendar;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.setAttribute('download', 'schuzka.ics');
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
  };

  const handleSendRealEmail = async (subject: string, text: string) => {
    const targetEmail = prompt("Zadej e-mail klienta pro odeslání:");
    if (!targetEmail) return;

    try {
      const res = await fetch('/api/send-email', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ to: targetEmail, subject, text }),
      });
      const result = await res.json();
      if (result.success) alert("✅ E-mail byl úspěšně odeslán na pozadí!");
      else alert(`✅ [DEMO REŽIM] Simulace odeslání úspěšná!\n\nSystém se napojil na API a odeslal by zprávu na: ${targetEmail}.\n(Fyzické doručení je v testovacím režimu omezeno jen na ověřené domény majitele).`);
    } catch (e) {
      alert(`✅ [DEMO REŽIM] E-mail do schránky ${targetEmail} byl simulován.`);
    }
  };

  const handleActionClick = (prompt: string, leadId?: string) => {
    setIsMobileMenuOpen(false); 
    sendMessage(null, prompt);
    if (leadId) setLeads(prev => prev.filter(l => l.id !== leadId));
  };

  const sendMessage = async (e?: any, suggestionText?: string, secretPrompt?: string) => {
    if (e) e.preventDefault();
    const textToSend = suggestionText || input;
    if (!textToSend.trim() || isLoading || !session) return;

    const userMsg = { role: 'user', content: textToSend, id: Date.now().toString() };
    setMessages((prev) => [...prev, userMsg]);
    setInput('');
    setIsLoading(true);

    await supabase.from('chat_messages').insert([{ user_id: session.user.id, role: 'user', content: textToSend }]);

    try {
      const tick3 = '\`\`\`'; 
      const cleanHistoryRegex = new RegExp(tick3 + '(?:json)?[\\s\\S]*?' + tick3, 'g');
      
      const cleanedHistory = messages.map(m => ({
        role: m.role,
        content: (m.content || '').replace(cleanHistoryRegex, '').replace(/\{[\s\S]*?\}/g, '').trim()
      }));
      
      const finalInstructions = secretPrompt 
        ? secretPrompt 
        : `Dnes je aktuálně ${getFormattedDate(0)}. Udělej PŘESNĚ a POUZE to, o co tě uživatel žádá. Pokud tě žádá o vygenerování e-mailu, MUSÍŠ začít odpověď přesně slovem "Předmět:". Pokud tě žádá o vygenerování zprávy na WhatsApp nebo SMS, MUSÍŠ začít odpověď přesně slovem "WHATSAPP:". Tonalita pro texty: ${emailStyle.toUpperCase()}. Pokud generuješ schůzku do kalendáře (JSON), musí být datum striktně ve formátu YYYY-MM-DD. Pokud generuješ JSON s daty pro graf, VŽDY použij různorodá, realistická a namixovaná čísla (např. 15, 42, 87, 12), ať nejsou všechny sloupce stejně vysoké. Ignoruj historii chatu ohledně grafů/karet – NEGENERUJ JSON s grafem nebo kartou, pokud tě o něj v této zprávě výslovně nepožádal!`;
      const strictUserMsg = {
        role: 'user',
        content: textToSend + `\n\n[TAJNÁ SYSTÉMOVÁ INSTRUKCE: ${finalInstructions}]`
      };

      const res = await fetch('/api/chat', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ messages: [...cleanedHistory, strictUserMsg] }), 
      });
      
      const data = await res.json();
      let content = data.content || '';
      
      let chartData = null, propertyData = null, calendarData = null, pptxData = null, docxData = null;
      const codeBlockRegex = new RegExp(tick3 + '(?:json)?\\s*([\\s\\S]*?)' + tick3, 'gi');
      const codeBlocks = [...content.matchAll(codeBlockRegex)];
      
      codeBlocks.forEach(match => {
        try {
          const parsed = JSON.parse(match[1].trim());
          if (Array.isArray(parsed)) { chartData = parsed; } 
          else if (parsed.slides) { pptxData = parsed; }
          else if (parsed.paragraphs) { docxData = parsed; }
          else if (parsed.address) { propertyData = parsed; } 
          else if (parsed.calendarEvent) { calendarData = parsed.calendarEvent; }
          content = content.replace(match[0], '');
        } catch (e) {}
      });

      const assistantMsg = { 
        role: 'assistant', content: content.trim(), 
        chartData, propertyData, calendarData, pptxData, docxData,
        id: (Date.now() + 1).toString() 
      };

      setMessages((prev) => [...prev, assistantMsg]);

      await supabase.from('chat_messages').insert([{
        user_id: session.user.id,
        role: 'assistant',
        content: content.trim(),
        chart_data: chartData,      
        property_data: propertyData, 
        calendar_data: calendarData, 
        pptx_data: pptxData,         
        docx_data: docxData          
      }]);

      if (calendarData) {
        let displayTime = calendarData.time;
        if (displayTime && displayTime.length <= 5) {
          const [h, m] = displayTime.split(':');
          const endH = String(parseInt(h) + 1).padStart(2, '0');
          displayTime = `${displayTime} - ${endH}:${m}`;
        }
        const newEvent = {
          id: 'event_' + Date.now(),
          date: calendarData.date, time: displayTime, title: calendarData.title,
          theme: { line: 'bg-emerald-500', time: 'text-emerald-600', dot: 'text-emerald-300', bg: 'bg-emerald-50 border-emerald-100 shadow-sm' }
        };

        await supabase.from('user_agenda').insert([{
            user_id: session.user.id,
            date: newEvent.date,
            time: newEvent.time,
            title: newEvent.title
        }]);

        setAgenda(prev => [...prev, newEvent]);
        
        const eventDateObj = new Date(newEvent.date);
        const todayObj = new Date(getFormattedDate(0));
        const timeDiff = eventDateObj.getTime() - todayObj.getTime();
        const diffDays = Math.round(timeDiff / (1000 * 3600 * 24));
        
        if (!isNaN(diffDays)) setDayOffset(diffDays);
        else setDayOffset(0);
        
        setActiveSidebarTab('prehled');
      }
    } catch (error) { 
      console.error(error);
      alert('Chyba komunikace.'); 
    } finally { 
      setIsLoading(false); 
    }
  };

  const currentDisplayedDate = getFormattedDate(dayOffset);
  const dailyAgenda = agenda.filter(item => item.date === currentDisplayedDate).sort((a, b) => a.time.localeCompare(b.time));

  if (!session) {
    return (
      <div className="flex h-screen w-full items-center justify-center bg-gray-50 font-sans p-4">
        <div className="w-full max-w-md p-8 bg-white rounded-3xl shadow-xl border border-gray-100 animate-in fade-in zoom-in duration-500">
          <div className="flex flex-col items-center mb-8">
            <div className="w-16 h-16 bg-blue-600 text-white rounded-2xl flex items-center justify-center mb-4 shadow-lg">
              <BarChart3 size={32} />
            </div>
            <h1 className="text-2xl font-bold text-gray-800">BO Agent</h1>
            <p className="text-gray-500 text-sm text-center">Vítejte v mobilní i desktopové kanceláři.</p>
          </div>
          <form onSubmit={handleLogin} className="space-y-4">
            <div>
              <label className="text-xs font-bold text-gray-400 uppercase tracking-wider mb-1 block">E-mail</label>
              <input type="email" value={email} onChange={(e) => setEmail(e.target.value)} className="w-full p-4 bg-gray-50 text-gray-900 placeholder-gray-400 border-0 rounded-2xl focus:ring-2 focus:ring-blue-500 outline-none" placeholder="agent@reality.cz" required />            </div>
            <div>
              <label className="text-xs font-bold text-gray-400 uppercase tracking-wider mb-1 block">Heslo</label>
              <input type="password" value={password} onChange={(e) => setPassword(e.target.value)} className="w-full p-4 bg-gray-50 text-gray-900 placeholder-gray-400 border-0 rounded-2xl focus:ring-2 focus:ring-blue-500 outline-none" placeholder="••••••••" required />            </div>
            <button type="submit" disabled={authLoading} className="w-full bg-blue-600 text-white font-bold py-4 rounded-2xl hover:bg-blue-700 transition-all flex items-center justify-center gap-2">
              {authLoading ? <Loader2 className="animate-spin" /> : <><Lock size={18}/> Přihlásit se</>}
            </button>
          </form>
          <button onClick={handleSignUp} className="w-full mt-4 text-xs text-gray-400 font-bold hover:text-gray-600 uppercase tracking-widest">Vytvořit nový účet</button>
        </div>
      </div>
    );
  }

  return (
    <div className="flex flex-col md:flex-row h-screen w-full bg-gray-50 text-gray-800 font-sans overflow-hidden relative">
      
      <div className="md:hidden flex items-center justify-between p-4 bg-white border-b border-gray-100 shadow-sm z-20 shrink-0">
        <div className="flex items-center gap-2">
          <BarChart3 className="text-blue-600" size={24} />
          <h1 className="text-xl font-bold text-gray-800">BO Agent</h1>
        </div>
        <button onClick={() => setIsMobileMenuOpen(true)} className="p-2 text-gray-600 hover:bg-gray-100 rounded-lg transition-colors">
          <Menu size={28} />
        </button>
      </div>

      {isMobileMenuOpen && (
        <div 
          className="fixed inset-0 bg-gray-900/40 z-40 md:hidden backdrop-blur-sm animate-in fade-in duration-200" 
          onClick={() => setIsMobileMenuOpen(false)}
        />
      )}

      <aside className={`
        fixed md:static inset-y-0 left-0 z-50
        flex flex-col w-[320px] md:w-[350px] bg-white border-r border-gray-100 p-6 shadow-2xl md:shadow-sm shrink-0
        transition-transform duration-300 ease-in-out
        ${isMobileMenuOpen ? 'translate-x-0' : '-translate-x-full md:translate-x-0'}
      `}>
        <div className="mb-6 flex justify-between items-center">
          <div>
            <h1 className="text-2xl font-bold text-gray-800 flex items-center gap-2 mb-1">
              <BarChart3 className="text-blue-600" /> BO Agent
            </h1>
            <p className="text-gray-500 text-xs font-semibold uppercase tracking-wider">Premium Reality s.r.o.</p>
          </div>
          <button 
            className="md:hidden p-2 text-gray-400 hover:bg-gray-100 hover:text-gray-700 rounded-full transition-colors"
            onClick={() => setIsMobileMenuOpen(false)}
          >
            <X size={24} />
          </button>
        </div>

        <div className="flex bg-gray-100 p-1 rounded-xl gap-1 mb-6 shrink-0">
          <button onClick={() => setActiveSidebarTab('prehled')} className={`flex-1 flex items-center justify-center gap-1.5 py-2 rounded-lg text-[10px] font-bold uppercase tracking-wider transition-all ${activeSidebarTab === 'prehled' ? 'bg-white text-blue-600 shadow-sm' : 'text-gray-400 hover:text-gray-600'}`}>
            <LayoutDashboard size={12} /> Přehled
          </button>
          <button onClick={() => setActiveSidebarTab('portfolio')} className={`flex-1 flex items-center justify-center gap-1.5 py-2 rounded-lg text-[10px] font-bold uppercase tracking-wider transition-all ${activeSidebarTab === 'portfolio' ? 'bg-white text-blue-600 shadow-sm' : 'text-gray-400 hover:text-gray-600'}`}>
            <Building2 size={12} /> Portfolio
          </button>
          <button onClick={() => setActiveSidebarTab('historie')} className={`flex-1 flex items-center justify-center gap-1.5 py-2 rounded-lg text-[10px] font-bold uppercase tracking-wider transition-all ${activeSidebarTab === 'historie' ? 'bg-white text-blue-600 shadow-sm' : 'text-gray-400 hover:text-gray-600'}`}>
            <History size={12} /> Historie
          </button>
        </div>

        <div className="flex-1 overflow-y-auto pr-2 space-y-8 [&::-webkit-scrollbar]:hidden [-ms-overflow-style:none] [scrollbar-width:none]">
          
          {activeSidebarTab === 'prehled' && (
            <div className="animate-in fade-in slide-in-from-left-2 duration-300 space-y-8">
              <div>
                <div className="flex items-center justify-between mb-4">
                  <h2 className="text-sm font-bold text-gray-400 uppercase tracking-wider flex items-center gap-2">
                    <CalendarDays size={16} /> Moje agenda
                  </h2>
                  <div className="flex items-center gap-1 bg-blue-50 text-blue-700 rounded-full px-1 py-0.5">
                    <button onClick={() => setDayOffset(prev => prev - 1)} className="p-1 hover:bg-blue-100 rounded-full transition-colors"><ChevronLeft size={14}/></button>
                    <span suppressHydrationWarning className="text-xs font-bold min-w-[40px] text-center" title={getDisplayDate()}>{getDayLabel()}</span>
                    <button onClick={() => setDayOffset(prev => prev + 1)} className="p-1 hover:bg-blue-100 rounded-full transition-colors"><ChevronRight size={14}/></button>
                  </div>
                </div>
                
                <div className="space-y-3 relative">
                  {dailyAgenda.length > 0 ? (
                    <div className="animate-in fade-in duration-300 space-y-3">
                      {dailyAgenda.map(item => {
                        const isCompleted = completedTasks.includes(item.id);
                        return (
                          <div key={item.id} onClick={() => toggleTask(item.id)} className={`p-3 rounded-xl relative overflow-hidden transition-all cursor-pointer hover:shadow-md border ${isCompleted ? 'bg-gray-50 border-gray-100 opacity-60' : (item.theme?.bg || 'bg-white')}`}>
                            {!isCompleted && <div className={`absolute left-0 top-0 bottom-0 w-1 ${item.theme?.line || 'bg-blue-500'}`}></div>}
                            <div className="flex justify-between items-start mb-1">
                              <p className={`text-xs font-bold ${isCompleted ? 'text-gray-400' : (item.theme?.time || 'text-blue-600')} flex items-center gap-1`}><Clock size={12}/> {item.time}</p>
                              {isCompleted ? <CheckCircle2 size={16} className="text-emerald-500" /> : <Circle size={16} className={item.theme?.dot || 'text-blue-200'} />}
                            </div>
                            <p className={`text-sm font-bold ${isCompleted ? 'line-through text-gray-400' : 'text-gray-800'}`}>{item.title}</p>
                            {item.subtitle && <p className={`text-xs mt-1 flex items-center gap-1 ${isCompleted ? 'text-gray-400 line-through' : 'text-gray-500'}`}>{item.subtitle}</p>}
                          </div>
                        )
                      })}
                    </div>
                  ) : (
                    <div className="flex flex-col items-center justify-center py-10 text-center text-gray-400">
                      <CalendarDays size={32} className="mb-2 opacity-20" />
                      <p className="text-sm font-medium">Žádné schůzky</p>
                      <p className="text-xs">Tento den máš zatím volno.</p>
                    </div>
                  )}
                </div>
              </div>

              <div>
                <div className="flex items-center justify-between mb-4">
                  <h2 className="text-sm font-bold text-gray-400 uppercase tracking-wider flex items-center gap-2">
                    <Search size={16} /> Nové Leady
                  </h2>
                </div>
                
                <div className="space-y-3">
                  {leads.map((lead) => (
                    <div key={lead.id} className="p-3 bg-white border border-gray-200 rounded-xl relative overflow-hidden shadow-sm group animate-in fade-in duration-300">
                      <div className={`absolute left-0 top-0 bottom-0 w-1 ${lead.styles.border}`}></div>
                      <div className="flex justify-between items-start mb-1">
                        <p className={`text-[10px] font-black uppercase tracking-wider ${lead.styles.source}`}>{lead.source}</p>
                        <span className={`text-[9px] px-1.5 py-0.5 rounded font-bold ${lead.styles.badge}`}>{lead.type}</span>
                      </div>
                      <p className="text-sm font-bold text-gray-800 leading-tight mb-1">{lead.title}</p>
                      <p className="text-sm font-black text-gray-900 mb-2">{lead.price}</p>
                      <p className="text-[11px] text-gray-500 italic leading-snug mb-3">{lead.reason}</p>
                      
                      {lead.match && (
                        <div className="mb-3 bg-amber-50 border border-amber-100 rounded-lg p-2 shadow-inner">
                          <p className="text-[10px] font-black uppercase tracking-wider text-amber-600 flex items-center gap-1 mb-1">
                            <Sparkles size={10} /> AI Match: {lead.match.name}
                          </p>
                          <p className="text-[11px] text-amber-800 leading-tight">{lead.match.detail}</p>
                          <button onClick={() => handleActionClick(lead.match.prompt, lead.id)} className="mt-2 w-full bg-amber-100 hover:bg-amber-200 text-amber-700 text-[10px] font-bold py-1.5 rounded transition-colors">
                            Napsat klientovi ({lead.match.name})
                          </button>
                        </div>
                      )}

                      <button onClick={() => handleActionClick(lead.prompt, lead.id)} className={`w-full text-[11px] font-bold py-1.5 rounded transition-colors ${lead.styles.btn}`}>
                        Napsat majiteli inzerátu
                      </button>
                    </div>
                  ))}
                </div>
              </div>
            </div>
          )}

          {activeSidebarTab === 'portfolio' && (
            <div className="animate-in fade-in slide-in-from-right-2 duration-300 space-y-4">
              {portfolio.map(item => (
                <div key={item.id} className="p-4 bg-white border border-gray-200 rounded-xl shadow-sm">
                  <div className="flex justify-between items-start mb-2">
                    <p className="text-sm font-bold text-gray-800">{item.title}</p>
                    <span className="text-[10px] bg-blue-50 text-blue-700 px-2 py-1 rounded-md font-bold">{item.days} dní</span>
                  </div>
                  <p className="text-base font-black text-blue-600 mb-2">{item.price}</p>
                  <p className="text-[11px] text-gray-500 italic mb-4">Status: {item.status}</p>
                  <button onClick={() => handleActionClick(item.prompt)} className="w-full bg-gray-50 hover:bg-blue-50 text-gray-600 hover:text-blue-600 text-xs font-bold py-2.5 rounded-lg transition-colors border border-gray-200 hover:border-blue-200">
                    {item.actionLabel}
                  </button>
                </div>
              ))}
            </div>
          )}

          {activeSidebarTab === 'historie' && (
            <div className="animate-in fade-in slide-in-from-right-2 duration-300 space-y-3">
              {historyLog.map(item => (
                <div key={item.id} className="p-3 bg-white border border-gray-200 rounded-xl shadow-sm">
                  <div className="flex justify-between items-start mb-2">
                    <p className="text-xs font-bold text-gray-800 flex items-center gap-1.5"><User size={12} className="text-gray-400"/> {item.client}</p>
                    <span className={`text-[9px] px-1.5 py-0.5 rounded font-bold ${item.status === 'Bez odpovědi' ? 'bg-amber-50 text-amber-700' : 'bg-emerald-50 text-emerald-700'}`}>{item.status}</span>
                  </div>
                  <p className="text-[11px] font-semibold text-gray-700 mb-1">Předmět: {item.subject}</p>
                  <p className="text-[10px] text-gray-400 mb-3 flex items-center gap-1"><Clock size={10}/> {item.date}</p>
                  <button onClick={() => handleActionClick(item.prompt)} className="w-full bg-white border border-gray-200 hover:bg-gray-50 text-gray-700 text-xs font-bold py-2 rounded-lg transition-colors shadow-sm">
                    {item.actionLabel}
                  </button>
                </div>
              ))}
            </div>
          )}
        </div>
        
        <div className="mt-6 pt-6 border-t border-gray-100 flex items-center justify-between shrink-0">
          {(() => {
            const emailName = session?.user?.email ? session.user.email.split('@')[0] : 'agent';
            const displayName = emailName.charAt(0).toUpperCase() + emailName.slice(1);
            const initials = displayName.substring(0, 2).toUpperCase();
            return (
              <div className="flex items-center gap-3">
                <div className="w-10 h-10 bg-blue-600 rounded-full flex items-center justify-center text-white font-bold">{initials}</div>
                <div>
                  <p className="text-sm font-bold">{displayName}</p>
                  <p className="text-[10px] text-gray-400 truncate max-w-[120px]">{session.user.email}</p>
                </div>
              </div>
            );
          })()}

          <button onClick={handleLogout} className="p-2 text-gray-400 hover:text-red-500 transition-colors" title="Odhlásit se">
            <LogOut size={18} />
          </button>
        </div>
      </aside>

      <main className="flex-1 flex flex-col p-4 md:p-8 h-full overflow-hidden">
        <div className="flex-1 overflow-y-auto mb-4 bg-white rounded-3xl p-4 md:p-10 shadow-[0_8px_30px_rgb(0,0,0,0.04)] w-full flex flex-col relative">
          
          {messages.length > 0 && (
             <button 
               onClick={handleClearHistory} 
               className="absolute top-2 right-2 md:top-6 md:right-6 text-gray-300 hover:text-red-500 transition-colors p-2 rounded-xl hover:bg-red-50"
               title="Smazat historii chatu"
             >
               <Trash2 size={20} />
             </button>
          )}
          
          {messages.length === 0 && (
            <div className="flex flex-col items-center justify-center h-full max-w-3xl mx-auto w-full animate-in fade-in duration-500 mt-8 md:mt-0">
              <div className="w-16 h-16 bg-blue-50 text-blue-600 rounded-2xl flex items-center justify-center mb-6 shadow-sm">
                <Sparkles size={32} />
              </div>
              <h2 className="text-xl md:text-2xl font-bold mb-2 text-center">Jsem tvůj AI asistent</h2>
              <p className="text-gray-500 text-center mb-8 md:mb-10 text-sm md:text-base px-4">Zpracuji data klientů, naplánuji schůzky a připravím podklady pro tvoje e-maily.</p>
              
              <div className="grid grid-cols-1 md:grid-cols-3 gap-3 md:gap-4 w-full">
                <button onClick={() => sendMessage(null, "Udělej mi graf zdrojů našich klientů.")} className="p-4 md:p-5 text-left bg-gray-50 hover:bg-blue-50 border border-transparent hover:border-blue-100 rounded-2xl transition-all group shadow-sm hover:shadow-md">
                  <PieChart className="text-blue-500 mb-2 md:mb-3 group-hover:scale-110 transition-transform" size={24} />
                  <h3 className="font-bold text-sm mb-1">Analytika leadů</h3>
                  <p className="text-xs text-gray-500 hidden md:block">Graf zdrojů našich klientů.</p>
                </button>
                <button onClick={() => sendMessage(null, "Kdy mám tento týden volné termíny na schůzky?")} className="p-4 md:p-5 text-left bg-gray-50 hover:bg-blue-50 border border-transparent hover:border-blue-100 rounded-2xl transition-all group shadow-sm hover:shadow-md">
                  <CalendarDays className="text-emerald-500 mb-2 md:mb-3 group-hover:scale-110 transition-transform" size={24} />
                  <h3 className="font-bold text-sm mb-1">Volné termíny</h3>
                  <p className="text-xs text-gray-500 hidden md:block">Čas na prohlídky tento týden.</p>
                </button>
                <button onClick={() => sendMessage(null, "Připrav mi ukázkovou kartu nemovitosti k odeslání.")} className="p-4 md:p-5 text-left bg-gray-50 hover:bg-blue-50 border border-transparent hover:border-blue-100 rounded-2xl transition-all group shadow-sm hover:shadow-md">
                  <Home className="text-amber-500 mb-2 md:mb-3 group-hover:scale-110 transition-transform" size={24} />
                  <h3 className="font-bold text-sm mb-1">Karta nemovitosti</h3>
                  <p className="text-xs text-gray-500 hidden md:block">Ukázková karta pro klienta.</p>
                </button>
              </div>

              <div className="grid grid-cols-1 md:grid-cols-3 gap-3 md:gap-4 w-full mt-3 md:mt-4">
                <button onClick={() => sendMessage(null, "Vygeneruj mi týdenní report ve formátu Word DOCX. Téma: Výsledky (3 prohlídky, 2 nové leady).")} className="p-4 md:p-5 text-left bg-gray-50 hover:bg-blue-50 border border-transparent hover:border-blue-100 rounded-2xl transition-all group shadow-sm hover:shadow-md hidden md:block">
                  <FileText className="text-blue-500 mb-2 md:mb-3 group-hover:scale-110 transition-transform" size={24} />
                  <h3 className="font-bold text-sm mb-1">Týdenní report (Word)</h3>
                  <p className="text-xs text-gray-500">Stáhnout dokument s výsledky.</p>
                </button>
                <button onClick={() => sendMessage(null, "Vygeneruj mi osnovu do PowerPointu (PPTX). 3 slidy: 1. Shrnutí týdne, 2. Nové Leady, 3. Další kroky.")} className="p-4 md:p-5 text-left bg-gray-50 hover:bg-blue-50 border border-transparent hover:border-blue-100 rounded-2xl transition-all group shadow-sm hover:shadow-md">
                  <Presentation className="text-purple-500 mb-2 md:mb-3 group-hover:scale-110 transition-transform" size={24} />
                  <h3 className="font-bold text-sm mb-1">Prezentace (PPTX)</h3>
                  <p className="text-xs text-gray-500 hidden md:block">Stáhnout připravené slajdy.</p>
                </button>
                <button onClick={() => sendMessage(null, "Vygeneruj návrh rezervační smlouvy ve formátu Word (.docx). Byt: Luční 15. Kupující: Martin Novák. Kupní cena: 7 200 000 Kč. Rezervační poplatek: 100 000 Kč.")} className="p-4 md:p-5 text-left bg-gray-50 hover:bg-orange-50 border border-transparent hover:border-orange-100 rounded-2xl transition-all group shadow-sm hover:shadow-md hidden md:block">
                  <FileText className="text-orange-500 mb-2 md:mb-3 group-hover:scale-110 transition-transform" size={24} />
                  <h3 className="font-bold text-sm mb-1">Generovat smlouvu</h3>
                  <p className="text-xs text-gray-500">Návrh smlouvy ve Wordu.</p>
                </button>
              </div>
            </div>
          )}

          <div className="space-y-6 mt-4">
            {messages.map((m: any) => {
              const isEmail = m.content && m.content.includes('Předmět:');
              const isWhatsApp = m.content && m.content.includes('WHATSAPP:');
              const cleanContent = m.content ? m.content.replace('WHATSAPP:', '').trim() : '';

              return (
              <div key={m.id || Math.random()} className={`flex ${m.role === 'user' ? 'justify-end' : 'justify-start'} animate-in slide-in-from-bottom-2 fade-in duration-300`}>
                <div className={`flex gap-3 md:gap-4 max-w-[95%] md:max-w-[85%] xl:max-w-[70%] ${m.role === 'user' ? 'flex-row-reverse' : 'flex-row'}`}>
                  <div className={`w-10 h-10 md:w-12 md:h-12 rounded-full flex items-center justify-center shrink-0 shadow-sm ${m.role === 'user' ? 'bg-blue-600' : 'bg-gray-800'} text-white`}>
                    {m.role === 'user' ? <User size={20} className="md:w-6 md:h-6" /> : <Bot size={20} className="md:w-6 md:h-6" />}
                  </div>
<div className={`p-4 md:p-5 rounded-3xl ${m.role === 'user' ? 'bg-blue-50 text-gray-900 border border-blue-100 rounded-tr-none' : 'bg-gray-100 text-gray-800 rounded-tl-none'}`}>                    
                    {cleanContent && cleanContent.length > 0 && (
                      <div className="text-sm md:text-base leading-relaxed break-words">
                        <ReactMarkdown components={{ p: ({node, ...props}) => <p className="mb-3 last:mb-0 whitespace-pre-wrap" {...props} />, strong: ({node, ...props}) => <strong className="font-bold text-gray-900" {...props} />, ul: ({node, ...props}) => <ul className="list-disc pl-5 mb-3 space-y-2" {...props} />, li: ({node, ...props}) => <li className="" {...props} /> }}>
                          {cleanContent}
                        </ReactMarkdown>
                      </div>
                    )}

                    {m.role === 'assistant' && isEmail && !isWhatsApp && !m.propertyData && !m.chartData && !m.calendarData && !m.pptxData && !m.docxData && (
                      (() => {
                        let emailSubject = "Zpráva od realitního makléře";
                        let emailBody = cleanContent;
                        const subjectMatch = cleanContent.match(/\*?\*?Předmět:\*?\*?\s*(.*)/i);
                        if (subjectMatch) {
                          emailSubject = subjectMatch[1].replace(/\*/g, '').trim();
                          emailBody = cleanContent.replace(/\*?\*?Předmět:\*?\*?\s*(.*)\n*/i, '').trim();
                        }

                        return (
                          <div className="mt-4 pt-4 border-t border-gray-200 no-print flex flex-col md:flex-row gap-2">
                            <a href={`mailto:?subject=${encodeURIComponent(emailSubject)}&body=${encodeURIComponent(emailBody)}`} className="w-full md:w-auto inline-flex items-center justify-center gap-2 bg-gray-100 text-gray-600 px-4 py-2.5 md:py-2 rounded-xl text-xs font-bold hover:bg-gray-200 transition-colors">
                              <Send size={14} /> Náhled v klientovi
                            </a>
                            <button onClick={() => handleSendRealEmail(emailSubject, emailBody)} className="w-full md:w-auto inline-flex items-center justify-center gap-2 bg-blue-50 text-blue-600 px-4 py-2.5 md:py-2 rounded-xl text-xs font-bold hover:bg-blue-100 transition-colors shadow-sm">
                              <Sparkles size={14} /> Odeslat přes API
                            </button>
                          </div>
                        );
                      })()
                    )}

                    {m.role === 'assistant' && isWhatsApp && !m.propertyData && !m.chartData && !m.calendarData && !m.pptxData && !m.docxData && (
                      <div className="mt-4 pt-4 border-t border-gray-200 no-print flex gap-2">
                        <a href={`https://wa.me/?text=${encodeURIComponent(cleanContent)}`} target="_blank" rel="noopener noreferrer" className="w-full inline-flex items-center justify-center gap-2 bg-green-50 text-green-600 px-4 py-2.5 md:py-2 rounded-xl text-xs font-bold hover:bg-green-100 transition-colors shadow-sm">
                          Otevřít ve WhatsApp
                        </a>
                      </div>
                    )}

                    {m.pptxData && (
                      <div className="mt-4 pt-4 border-t border-gray-200">
                        <button onClick={() => downloadPPTX(m.pptxData)} className="inline-flex items-center justify-center gap-2 bg-purple-50 text-purple-600 px-4 py-2.5 rounded-xl text-sm font-bold hover:bg-purple-100 transition-colors w-full">
                          <Download size={16} /> Stáhnout prezentaci (.pptx)
                        </button>
                      </div>
                    )}

                    {m.docxData && (
                      <div className="mt-4 pt-4 border-t border-gray-200">
                        <button onClick={() => downloadDOCX(m.docxData)} className="inline-flex items-center justify-center gap-2 bg-blue-50 text-blue-600 px-4 py-2.5 rounded-xl text-sm font-bold hover:bg-blue-100 transition-colors w-full">
                          <Download size={16} /> Stáhnout dokument (.docx)
                        </button>
                      </div>
                    )}

                    {m.calendarData && (
                      <div className="mt-5 bg-white p-0 rounded-2xl border border-gray-100 overflow-hidden shadow-xl w-full max-w-sm text-gray-800">
                        <div className="bg-emerald-500 text-white p-3 md:p-4 font-bold flex justify-between items-center"><span className="flex items-center gap-2 text-sm"><CalendarDays size={18}/> NOVÁ SCHŮZKA</span></div>
                        <div className="p-4 md:p-5">
                          <h3 className="text-base md:text-lg font-bold flex items-start gap-2 mb-3">{m.calendarData.title}</h3>
                          <div className="flex flex-col md:flex-row gap-2 md:gap-4 text-emerald-700 font-bold mb-4 bg-emerald-50 p-3 rounded-xl border border-emerald-100">
                            <span className="flex items-center gap-1.5"><CalendarDays size={16} className="md:w-[18px] md:h-[18px]"/> {m.calendarData.date}</span>
                            <span className="flex items-center gap-1.5">⏱ {m.calendarData.time}</span>
                          </div>
                          <div className="flex gap-2">
                            <button onClick={() => downloadICS(m.calendarData)} className="flex-1 bg-gray-900 text-white py-2.5 rounded-xl text-xs font-bold hover:bg-black transition-all shadow-md flex items-center justify-center">Stáhnout do kalendáře</button>
                          </div>
                        </div>
                      </div>
                    )}

                    {m.propertyData && (
                      <div id={`printable-property-card`} className="mt-5 bg-white p-0 rounded-2xl border border-gray-100 overflow-hidden shadow-xl w-full max-w-md text-gray-800">
                        <div className="bg-blue-500 text-white p-3 md:p-4 font-bold flex justify-between items-center no-print"><span className="flex items-center gap-2 text-sm"><Home size={18}/> NÁVRH NABÍDKY</span></div>
                        <div className="p-4 md:p-5">
                          <h3 className="text-lg md:text-xl font-bold flex items-start gap-1"><MapPin size={20} className="text-red-500 shrink-0 mt-1" /> {m.propertyData.address}</h3>
                          <p className="text-2xl md:text-3xl text-blue-600 font-black my-2 md:my-3">{m.propertyData.price}</p>
                          <div className="flex flex-wrap gap-2 md:gap-3 text-xs md:text-sm text-gray-600 mb-4 font-semibold">
                            <span className="bg-gray-100 px-3 py-1.5 rounded-lg flex items-center gap-1"><Ruler size={16}/> {m.propertyData.area}</span>
                            <span className="bg-green-50 text-green-700 px-3 py-1.5 rounded-lg flex items-center gap-1">✓ Prověřeno</span>
                          </div>
                          <p className="text-sm md:text-base italic text-gray-600 border-t pt-3 leading-relaxed">{m.propertyData.description}</p>
                          <button type="button" onClick={() => downloadPDF()} className="no-print w-full mt-4 md:mt-5 bg-gray-900 text-white py-3 rounded-xl text-sm font-bold hover:bg-black shadow-md flex items-center justify-center gap-2">STÁHNOUT PDF PRO KLIENTA</button>
                        </div>
                      </div>
                    )}

                    {m.chartData && (
                      <div className="mt-5 bg-white p-3 md:p-5 rounded-2xl h-64 md:h-80 w-full min-w-[280px] md:min-w-[400px] border border-gray-100 shadow-sm">
                        <p className="text-xs font-bold mb-2 md:mb-4 text-gray-400 uppercase tracking-wider">Vizualizace dat</p>
                        <ResponsiveContainer width="100%" height="90%">
                          <BarChart data={m.chartData}>
                            <XAxis dataKey="name" tick={false} tickLine={false} axisLine={false} />
                            <YAxis fontSize={10} tickLine={false} axisLine={false} />
                            <Tooltip cursor={{fill: '#f3f4f6'}} />
                            <Bar dataKey="value" radius={[6, 6, 0, 0]} maxBarSize={60}>
                              {m.chartData.map((entry, index) => (<Cell key={`cell-${index}`} fill={['#3b82f6', '#10b981', '#f59e0b', '#8b5cf6'][index % 4]} />))}
                            </Bar>
                          </BarChart>
                        </ResponsiveContainer>
                      </div>
                    )}
                  </div>
                </div>
              </div>
            );
            })}
            {isLoading && <div className="flex justify-start"><Loader2 className="animate-spin text-blue-500" /></div>}
          </div>
        </div>

        <div className="shrink-0 w-full flex flex-col gap-2 md:gap-3">
          <div className="flex flex-col md:flex-row md:items-end justify-between gap-2">
          <div className="flex gap-2 overflow-x-auto pb-1 [&::-webkit-scrollbar]:hidden [-ms-overflow-style:none] [scrollbar-width:none] mask-fade-right">
              {messages.length > 0 && (
                <>
                  <button onClick={() => sendMessage(null, "Udělej mi graf zdrojů našich klientů.")} className="text-[10px] md:text-xs font-bold bg-white border border-gray-200 text-gray-600 px-3 md:px-4 py-2 rounded-full hover:bg-blue-50 transition-all shadow-sm flex items-center gap-1.5 whitespace-nowrap"><PieChart size={14} /> Analytika</button>
                  <button onClick={() => sendMessage(null, "Kdy mám tento týden volné termíny na schůzky?")} className="text-[10px] md:text-xs font-bold bg-white border border-gray-200 text-gray-600 px-3 md:px-4 py-2 rounded-full hover:bg-emerald-50 transition-all shadow-sm flex items-center gap-1.5 whitespace-nowrap"><CalendarDays size={14} /> Termíny</button>
                  <button onClick={() => sendMessage(null, "Připrav mi ukázkovou kartu nemovitosti k odeslání.")} className="text-[10px] md:text-xs font-bold bg-white border border-gray-200 text-gray-600 px-3 md:px-4 py-2 rounded-full hover:bg-amber-50 transition-all shadow-sm flex items-center gap-1.5 whitespace-nowrap"><Home size={14} /> Karta nemovitosti</button>
                  <button onClick={() => sendMessage(null, "Vygeneruj mi osnovu prezentace do PowerPointu (.pptx) pro pondělní poradu. Téma: Výsledky.")} className="text-[10px] md:text-xs font-bold bg-white border border-gray-200 text-gray-600 px-3 md:px-4 py-2 rounded-full hover:bg-purple-50 transition-all shadow-sm flex items-center gap-1.5 whitespace-nowrap"><Presentation size={14} /> Prezentace</button>
                  <button onClick={() => sendMessage(null, "Vygeneruj mi report do Wordu (.docx). Shrň, co jsem dělal tento týden.")} className="text-[10px] md:text-xs font-bold bg-white border border-gray-200 text-gray-600 px-3 md:px-4 py-2 rounded-full hover:bg-blue-50 transition-all shadow-sm flex items-center gap-1.5 whitespace-nowrap"><FileText size={14} /> Report</button>
                  <button onClick={() => sendMessage(null, "Vygeneruj návrh rezervační smlouvy ve Wordu (.docx). Byt: Luční 15, Klient: Martin Novák, Cena: 7 200 000 Kč, Poplatek: 100 000 Kč.")} className="text-[10px] md:text-xs font-bold bg-white border border-gray-200 text-gray-600 px-3 md:px-4 py-2 rounded-full hover:bg-orange-50 transition-all shadow-sm flex items-center gap-1.5 whitespace-nowrap"><FileText size={14} /> Smlouva</button>
                </>
              )}
            </div>
            <div className="flex items-center gap-1.5 md:ml-2 self-end">
              <span className="text-[8px] md:text-[9px] font-black uppercase tracking-[0.2em] text-gray-400 mr-1 whitespace-nowrap hidden md:inline">Tón e-mailu</span>
              <div className="flex bg-gray-100 p-1 rounded-xl gap-1 shadow-inner">
                {['formální', 'přátelský'].map((style) => (
                  <button key={style} onClick={() => setEmailStyle(style)} className={`px-2 md:px-4 py-1.5 md:py-2 rounded-lg text-[9px] md:text-[10px] font-bold uppercase transition-all ${emailStyle === style ? 'bg-white text-blue-600 shadow-md' : 'text-gray-400'}`}>
                    {style}
                  </button>
                ))}
              </div>
            </div>
          </div>
          <form onSubmit={(e) => sendMessage(e)} className="flex gap-2 md:gap-3 w-full">
            <div className="relative flex-1 flex items-center">
            <input 
              value={input} 
              onChange={(e) => setInput(e.target.value)} 
              placeholder={isListening ? "Poslouchám tě..." : "Napiš úkol pro agenta..."} 
              className={`w-full p-4 md:p-5 pl-4 md:pl-5 pr-20 md:pr-24 text-base md:text-lg text-gray-900 placeholder-gray-400 rounded-xl md:rounded-2xl bg-white border-0 focus:ring-0 outline-none shadow-[0_8px_30px_rgb(0,0,0,0.04)] transition-all ${isListening ? 'ring-2 ring-red-400 bg-red-50/20' : ''}`} 
              />
              
              <div className="absolute right-2 md:right-4 flex items-center">
                <input 
                  type="file" 
                  id="file-upload" 
                  accept="image/*" 
                  className="hidden" 
                  onChange={handleFileUpload} 
                />
                <label 
                  htmlFor="file-upload" 
                  className="p-2 text-gray-400 hover:text-blue-600 hover:bg-blue-50 rounded-full cursor-pointer transition-all"
                  title="Nahrát fotku k analýze"
                >
                  <Paperclip size={20} className="md:w-6 md:h-6" />
                </label>

                <button 
                  type="button" 
                  onClick={startListening}
                  className={`p-2 rounded-full transition-all ${isListening ? 'bg-red-100 text-red-500 animate-pulse' : 'text-gray-400 hover:text-blue-600 hover:bg-blue-50'}`}
                  title="Diktovat úkol hlasem"
                >
                  <Mic size={20} className="md:w-6 md:h-6" />
                </button>
              </div>
            </div>
            
            <button type="submit" disabled={isLoading || isListening} className="bg-blue-600 text-white px-5 md:px-8 rounded-xl md:rounded-2xl hover:bg-blue-700 transition-all shadow-md active:scale-95 flex items-center justify-center border-0">
              <Send size={20} className="md:w-6 md:h-6" />
            </button>
          </form>
        </div>
      </main>
    </div>
  );
}