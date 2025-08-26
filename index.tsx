import React, { useState, useCallback, useMemo, useEffect } from 'react';
import { createRoot } from 'react-dom/client';

declare var XLSX: any; // Declare XLSX from sheetjs library

// --- Type Definitions ---
interface FlashcardData {
  number: string;
  question: string;
  answer: string;
}

interface CardState {
  currentIndex: number;
  showAnswer: boolean;
}

// --- Sample Data ---
const SAMPLE_FLASHCARDS: FlashcardData[] = [
    { number: '1', question: '갈매기', answer: 'gull\n바다 근처에서 흔히 볼 수 있는 새입니다.' },
    { number: '2', question: '늑대', answer: 'wolf' },
    { number: '3', question: '사자', answer: 'lion' },
    { number: '4', question: '호랑이', answer: 'tiger' },
    { number: '5', question: '코끼리', answer: 'elephant' },
    { number: '6', question: '기린', answer: 'giraffe' },
    { number: '7', question: '원숭이', answer: 'monkey' },
    { number: '8', question: '고양이', answer: 'cat' },
    { number: '9', question: '강아지', answer: 'dog' },
    { number: '10', question: '토끼', answer: 'rabbit' },
    { number: '11', question: '곰', answer: 'bear' },
    { number: '12', question: '여우', answer: 'fox' },
    { number: '13', question: '돼지', answer: 'pig' },
    { number: '14', question: '소', answer: 'cow' },
    { number: '15', question: '말', answer: 'horse' },
    { number: '16', question: '닭', answer: 'chicken' },
    { number: '17', question: '오리', answer: 'duck' },
    { number: '18', question: '뱀', answer: 'snake' },
    { number: '19', question: '거북이', answer: 'turtle' },
    { number: '20', question: '물고기', answer: 'fish' },
    { number: '21', question: '나무', answer: 'tree' },
    { number: '22', question: '하늘', answer: 'sky' },
    { number: '23', question: '바다', answer: 'sea' },
    { number: '24', question: '강', answer: 'river' },
    { number: '25', question: '산', answer: 'mountain' },
    { number: '26', question: '책', answer: 'book' },
    { number: '27', question: '연필', answer: 'pencil' },
    { number: '28', question: '의자', answer: 'chair' },
    { number: '29', question: '책상', answer: 'desk' },
    { number: '30', question: '문', answer: 'door' },
    { number: '31', question: '창문', answer: 'window' },
    { number: '32', question: '집', answer: 'house' },
    { number: '33', question: '학교', answer: 'school' },
    { number: '34', question: '병원', answer: 'hospital' },
    { number: '35', question: '약국', answer: 'pharmacy' },
    { number: '36', question: '경찰서', answer: 'police station' },
    { number: '37', question: '소방서', answer: 'fire station' },
    { number: '38', question: '우체국', answer: 'post office' },
    { number: '39', question: '은행', answer: 'bank' },
    { number: '40', question: '가게', answer: 'store' },
    { number: '41', question: '시장', answer: 'market' },
    { number: '42', question: '공원', answer: 'park' },
    { number: '43', question: '지하철', answer: 'subway' },
    { number: '44', question: '버스', answer: 'bus' },
    { number: '45', question: '택시', answer: 'taxi' },
    { number: '46', question: '비행기', answer: 'airplane' },
    { number: '47', question: '배', answer: 'ship' },
    { number: '48', question: '자전거', answer: 'bicycle' },
    { number: '49', question: '자동차', answer: 'car' },
    { number: '50', question: '기차', answer: 'train' },
    { number: '51', question: '음식', answer: 'food' },
    { number: '52', question: '밥', answer: 'rice' },
    { number: '53', question: '물', answer: 'water' },
    { number: '54', question: '빵', answer: 'bread' },
    { number: '55', question: '우유', answer: 'milk' },
    { number: '56', question: '과일', answer: 'fruit' },
    { number: '57', question: '사과', answer: 'apple' },
    { number: '58', question: '바나나', answer: 'banana' },
    { number: '59', question: '포도', answer: 'grape' },
    { number: '60', question: '딸기', answer: 'strawberry' },
    { number: '61', question: '오렌지', answer: 'orange' },
    { number: '62', question: '수박', answer: 'watermelon' },
    { number: '63', question: '채소', answer: 'vegetable' },
    { number: '64', question: '당근', answer: 'carrot' },
    { number: '65', question: '오이', answer: 'cucumber' },
    { number: '66', question: '감자', answer: 'potato' },
    { number: '67', question: '고구마', answer: 'sweet potato' },
    { number: '68', question: '양파', answer: 'onion' },
    { number: '69', question: '마늘', answer: 'garlic' },
    { number: '70', 'question': '고추', 'answer': 'chili pepper' },
    { number: '71', question: '옷', answer: 'clothes' },
    { number: '72', question: '바지', answer: 'pants' },
    { number: '73', question: '치마', answer: 'skirt' },
    { number: '74', question: '셔츠', answer: 'shirt' },
    { number: '75', question: '신발', answer: 'shoes' },
    { number: '76', question: '양말', answer: 'socks' },
    { number: '77', question: '모자', answer: 'hat' },
    { number: '78', question: '안경', answer: 'glasses' },
    { number: '79', question: '시계', answer: 'watch' },
    { number: '80', question: '가방', answer: 'bag' },
    { number: '81', question: '가족', answer: 'family' },
    { number: '82', question: '아버지', answer: 'father' },
    { number: '83', question: '어머니', answer: 'mother' },
    { number: '84', question: '형', answer: 'older brother (m)' },
    { number: '85', question: '누나', answer: 'older sister (m)' },
    { number: '86', question: '오빠', answer: 'older brother (f)' },
    { number: '87', question: '언니', answer: 'older sister (f)' },
    { number: '88', question: '동생', answer: 'younger sibling' },
    { number: '89', question: '친구', answer: 'friend' },
    { number: '90', question: '사랑', answer: 'love' },
    { number: '91', question: '행복', answer: 'happiness' },
    { number: '92', question: '슬픔', answer: 'sadness' },
    { number: '93', question: '화', answer: 'anger' },
    { number: '94', question: '웃음', answer: 'laughter' },
    { number: '95', question: '눈물', answer: 'tear' },
    { number: '96', question: '시간', answer: 'time' },
    { number: '97', question: '오늘', answer: 'today' },
    { number: '98', question: '내일', answer: 'tomorrow' },
    { number: '99', question: '어제', answer: 'yesterday' },
    { number: '100', question: '지금', answer: 'now' },
];

interface CardProps {
  cardState: CardState;
  allFlashcards: FlashcardData[];
  fontSize: number;
  isMain?: boolean;
  isHighlighted?: boolean;
  onCardClick: () => void;
  onPlayAudio: () => void;
  onNumberChange: (newNumber: string) => void;
  onCopy?: () => void;
  onPrev?: () => void;
  onNext?: () => void;
}

// --- Card Component ---
const Card: React.FC<CardProps> = ({
  cardState,
  allFlashcards,
  fontSize,
  isMain = false,
  isHighlighted = false,
  onCardClick,
  onPlayAudio,
  onNumberChange,
  onCopy,
  onPrev,
  onNext,
}) => {
  const { currentIndex, showAnswer } = cardState;
  const cardData = allFlashcards[currentIndex];

  const [isEditingNumber, setIsEditingNumber] = useState(false);
  const [numberInputValue, setNumberInputValue] = useState(cardData?.number || '');

  useEffect(() => {
    if (cardData) {
      setNumberInputValue(cardData.number);
    }
  }, [cardData]);

  const handleControlClick = (e: React.MouseEvent) => {
    e.stopPropagation(); // Prevent card click when using controls
  };

  const handleNumberSubmit = (e: React.KeyboardEvent<HTMLInputElement>) => {
    if (e.key === 'Enter') {
      onNumberChange(numberInputValue);
      setIsEditingNumber(false);
    }
  };
  
  const handleNumberEditClick = (e: React.MouseEvent) => {
    e.stopPropagation();
    setIsEditingNumber(true);
  }

  if (!cardData) {
    return (
      <div className={`card ${isMain ? 'main-card' : ''}`}>
        <div className="placeholder">{isMain ? 'Upload a file (CSV, TXT, or Excel) to begin.' : '...'}</div>
      </div>
    );
  }

  return (
    <div className={`card ${isMain ? 'main-card' : ''} ${isHighlighted ? 'highlighted' : ''}`} onClick={onCardClick} style={{ fontSize: `${fontSize}px` }}>
      <div className="card-controls" onClick={handleControlClick}>
        <button className="control-button" title="Play audio" aria-label="Play audio" onClick={onPlayAudio}>
          <svg xmlns="http://www.w3.org/2000/svg" height="20px" viewBox="0 0 24 24" width="20px" fill="currentColor"><path d="M0 0h24v24H0V0z" fill="none"/><path d="M3 9v6h4l5 5V4L7 9H3zm13.5 3c0-1.77-1.02-3.29-2.5-4.03v8.05c1.48-.73 2.5-2.25 2.5-4.02zM14 3.23v2.06c2.89.86 5 3.54 5 6.71s-2.11 5.85-5 6.71v2.06c4.01-.91 7-4.49 7-8.77s-2.99-7.86-7-8.77z"/></svg>
        </button>
      </div>

      {(isMain || !isMain) && onPrev && onNext && (
        <>
            <button className="nav-button left" onClick={(e) => { e.stopPropagation(); onPrev(); }} aria-label={isMain ? "Previous" : "Hide answer"}>
              <svg xmlns="http://www.w3.org/2000/svg" height="24px" viewBox="0 0 24 24" width="24px" fill="currentColor"><path d="M0 0h24v24H0V0z" fill="none"/><path d="M15.41 7.41L14 6l-6 6 6 6 1.41-1.41L10.83 12z"/></svg>
            </button>
            <button className="nav-button right" onClick={(e) => { e.stopPropagation(); onNext(); }} aria-label={isMain ? "Next" : "Show answer"}>
              <svg xmlns="http://www.w3.org/2000/svg" height="24px" viewBox="0 0 24 24" width="24px" fill="currentColor"><path d="M0 0h24v24H0V0z" fill="none"/><path d="M10 6L8.59 7.41 13.17 12l-4.58 4.59L10 18l6-6z"/></svg>
            </button>
        </>
      )}

      <div className="card-content">
        <div className="card-question-line">
            {isEditingNumber ? (
                <input
                    type="text"
                    className="card-header-input"
                    value={numberInputValue}
                    onChange={(e) => setNumberInputValue(e.target.value)}
                    onKeyDown={handleNumberSubmit}
                    onBlur={() => setIsEditingNumber(false)}
                    onClick={(e) => e.stopPropagation()}
                    autoFocus
                />
            ) : (
                <p className="card-header" onClick={handleNumberEditClick}>
                    #{cardData.number}
                </p>
            )}
            <p className="card-question">{cardData.question}</p>
        </div>
        {showAnswer && <p className="card-answer">{cardData.answer}</p>}
      </div>

      {!isMain && onCopy && (
        <button className="copy-button" onClick={(e) => { e.stopPropagation(); onCopy(); }}>
          Main
        </button>
      )}
    </div>
  );
};


// --- Main App Component ---
const App: React.FC = () => {
  const LOCAL_STORAGE_KEY = 'flashcardAppState';
  
  const [flashcards, setFlashcards] = useState<FlashcardData[]>(SAMPLE_FLASHCARDS);
  const [fontSize, setFontSize] = useState<number>(11);
  
  const initialMainCardState: CardState = { currentIndex: 0, showAnswer: false };
  const initialAuxCardState: CardState = { currentIndex: 0, showAnswer: false };

  const [mainCardState, setMainCardState] = useState<CardState>(initialMainCardState);
  const [auxCardStates, setAuxCardStates] = useState<CardState[]>(() => Array(20).fill(null).map((_, i) => ({
      ...initialAuxCardState,
      currentIndex: i % SAMPLE_FLASHCARDS.length,
  })));
  const [highlightedAuxCards, setHighlightedAuxCards] = useState(new Set<number>());
  const [touchStartX, setTouchStartX] = useState<number | null>(null);

  // Load state from localStorage on initial render
  useEffect(() => {
    try {
      const savedStateJSON = localStorage.getItem(LOCAL_STORAGE_KEY);
      if (savedStateJSON) {
        const savedState = JSON.parse(savedStateJSON);
        // Ensure all necessary state properties exist before loading from localStorage.
        // This allows an empty set of flashcards to be a valid, loadable state.
        if (
          savedState.flashcards !== undefined &&
          savedState.mainCardState !== undefined &&
          savedState.auxCardStates !== undefined &&
          savedState.fontSize !== undefined &&
          savedState.highlightedAuxCards !== undefined
        ) {
            setFlashcards(savedState.flashcards);
            setMainCardState(savedState.mainCardState);
            setAuxCardStates(savedState.auxCardStates);
            setFontSize(savedState.fontSize);
            setHighlightedAuxCards(new Set(savedState.highlightedAuxCards));
        }
      }
    } catch (error) {
        console.error("Could not load state from localStorage:", error);
    }
  }, []);

  // Save state to localStorage whenever it changes
  useEffect(() => {
    try {
        const stateToSave = {
            flashcards,
            mainCardState,
            auxCardStates,
            fontSize,
            highlightedAuxCards: Array.from(highlightedAuxCards), // Convert Set to Array for JSON
        };
        localStorage.setItem(LOCAL_STORAGE_KEY, JSON.stringify(stateToSave));
    } catch (error) {
        console.error("Could not save state to localStorage:", error);
    }
  }, [flashcards, mainCardState, auxCardStates, fontSize, highlightedAuxCards]);


  const handleFileChange = (event: React.ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0];
    if (!file) return;

    const reader = new FileReader();

    const processFlashcards = (parsedFlashcards: FlashcardData[]) => {
      if (parsedFlashcards.length > 0) {
        setFlashcards(parsedFlashcards);
        setMainCardState(initialMainCardState);
        setAuxCardStates(Array(20).fill(null).map((_, i) => ({
          ...initialAuxCardState,
          currentIndex: i % parsedFlashcards.length,
        })));
        setHighlightedAuxCards(new Set());
      } else {
        setFlashcards([]);
      }
    };

    const fileName = file.name.toLowerCase();
    if (fileName.endsWith('.xlsx') || fileName.endsWith('.xls')) {
      reader.onload = (e) => {
        try {
          const data = e.target?.result;
          const workbook = XLSX.read(data, { type: 'array' });
          const sheetName = workbook.SheetNames[0];
          const worksheet = workbook.Sheets[sheetName];
          const json: (string | number)[][] = XLSX.utils.sheet_to_json(worksheet, { header: 1 });

          const parsedFlashcards: FlashcardData[] = json
            .filter(row => row && row.length > 0 && row.some(cell => cell !== null && cell !== ''))
            .map((row, index) => ({
              number: String(row[0] ?? (index + 1)).trim(),
              question: String(row[1] ?? '').trim(),
              answer: String(row[2] ?? '').trim(),
            }));

          processFlashcards(parsedFlashcards);
        } catch (error) {
          console.error("Error parsing Excel file:", error);
          alert("Could not parse the Excel file. Please ensure it's a valid format.");
        }
      };
      reader.readAsArrayBuffer(file);
    } else { // Handle .txt and .csv
      reader.onload = (e) => {
        const text = e.target?.result as string;
        const lines = text.split('\n').filter(line => line.trim() !== '');
        const parsedFlashcards: FlashcardData[] = lines.map((line, index) => {
          const parts = line.split('|');
          const number = parts[0]?.trim() || String(index + 1);
          const question = parts[1]?.trim() || '';
          const answer = parts.slice(2).join('|').trim() || '';
          return { number, question, answer };
        });
        processFlashcards(parsedFlashcards);
      };
      reader.readAsText(file, 'UTF-8');
    }

    event.target.value = ''; // Reset file input
  };

  const createCardClickHandler = useCallback((isMain: boolean, index?: number) => () => {
    if (flashcards.length === 0) return;
    if (isMain) {
      setMainCardState(prev => !prev.showAnswer
        ? { ...prev, showAnswer: true }
        : { ...prev, showAnswer: false, currentIndex: (prev.currentIndex + 1) % flashcards.length }
      );
    } else {
      // For aux cards, click toggles highlight
      setHighlightedAuxCards(prev => {
        const newSet = new Set(prev);
        if (newSet.has(index!)) {
          newSet.delete(index!);
        } else {
          newSet.add(index!);
        }
        return newSet;
      });
    }
  }, [flashcards.length]);

  const handleNextState = useCallback(() => {
    if (flashcards.length === 0) return;
    setMainCardState(prev => !prev.showAnswer
      ? { ...prev, showAnswer: true }
      : { ...prev, showAnswer: false, currentIndex: (prev.currentIndex + 1) % flashcards.length }
    );
  }, [flashcards.length]);

  const handlePrevState = useCallback(() => {
    if (flashcards.length === 0) return;
    setMainCardState(prev => prev.showAnswer
      ? { ...prev, showAnswer: false }
      : { ...prev, showAnswer: true, currentIndex: (prev.currentIndex - 1 + flashcards.length) % flashcards.length }
    );
  }, [flashcards.length]);

  const handleAuxNextState = useCallback((index: number) => {
    if (flashcards.length === 0) return;
    setAuxCardStates(prev => prev.map((s, i) => (i === index ? { ...s, showAnswer: true } : s)));
  }, [flashcards.length]);

  const handleAuxPrevState = useCallback((index: number) => {
    if (flashcards.length === 0) return;
    setAuxCardStates(prev => prev.map((s, i) => (i === index ? { ...s, showAnswer: false } : s)));
  }, [flashcards.length]);
  
  const handleAuxToggleAnswer = useCallback((index: number) => {
    if (flashcards.length === 0) return;
    setAuxCardStates(prev =>
        prev.map((s, i) => (i === index ? { ...s, showAnswer: !s.showAnswer } : s))
    );
  }, [flashcards.length]);

  const handleMainCardWheel = useCallback((event: React.WheelEvent) => {
    event.preventDefault();
    if (event.deltaY > 0) { // Wheel down (next state)
      handleNextState();
    } else { // Wheel up (previous state)
      handlePrevState();
    }
  }, [handleNextState, handlePrevState]);

  const handleTouchStart = (e: React.TouchEvent) => {
    setTouchStartX(e.targetTouches[0].clientX);
  };
  
  const handleMainCardTouchEnd = (e: React.TouchEvent) => {
      if (touchStartX === null) return;
  
      const touchEndX = e.changedTouches[0].clientX;
      const xDiff = touchStartX - touchEndX;
      const swipeThreshold = 50; // pixels
  
      if (Math.abs(xDiff) > swipeThreshold) {
          if (xDiff > 0) { // Swiped Left
              handlePrevState();
          } else { // Swiped Right
              handleNextState();
          }
      }
      setTouchStartX(null);
  };

  const createAuxCardTouchEndHandler = useCallback((index: number) => (e: React.TouchEvent) => {
    if (touchStartX === null) return;

    const touchEndX = e.changedTouches[0].clientX;
    const xDiff = touchStartX - touchEndX;
    const swipeThreshold = 50;

    if (Math.abs(xDiff) > swipeThreshold) {
        handleAuxToggleAnswer(index);
    }
    setTouchStartX(null);
  }, [touchStartX, handleAuxToggleAnswer]);
  
  const createAuxCardWheelHandler = useCallback((index: number) => (event: React.WheelEvent) => {
    event.preventDefault();
    if (flashcards.length === 0) return;

    if (event.deltaY > 0) { // Wheel down -> Show answer
      handleAuxNextState(index);
    } else { // Wheel up -> Hide answer
      handleAuxPrevState(index);
    }
  }, [flashcards.length, handleAuxNextState, handleAuxPrevState]);


  const handleFontSizeChange = (direction: 'increase' | 'decrease') => {
    const amount = direction === 'increase' ? 1 : -1;
    setFontSize(prev => Math.max(8, prev + amount));
  };

  const createAudioHandler = useCallback((isMain: boolean, index?: number) => () => {
    if (flashcards.length === 0) return;

    if (!('speechSynthesis' in window)) {
        alert("Sorry, your browser doesn't support text-to-speech.");
        console.error("Browser does not support the Web Speech API.");
        return;
    }

    const state = isMain ? mainCardState : auxCardStates[index!];
    const cardData = flashcards[state.currentIndex];

    if (cardData && cardData.answer) {
        // Stop any speech that is currently active.
        window.speechSynthesis.cancel();

        // Replace newline characters with a period and space for a more natural pause.
        const textToSpeak = cardData.answer.replace(/\n/g, '. ');
        const utterance = new SpeechSynthesisUtterance(textToSpeak);

        // Basic language detection to set the voice language.
        const hasKorean = /[\uac00-\ud7a3]/.test(textToSpeak);
        utterance.lang = hasKorean ? 'ko-KR' : 'en-US';
        
        // Let the browser pick the default voice for the specified language.
        window.speechSynthesis.speak(utterance);
    }
  }, [flashcards, mainCardState, auxCardStates]);

  const createNumberChangeHandler = useCallback((isMain: boolean, cardIndex?: number) => (newNumber: string) => {
    const targetIndex = flashcards.findIndex(card => card.number === newNumber);
    if (targetIndex === -1) return; // Number not found

    const setState = isMain ? setMainCardState : (updater) => {
        setAuxCardStates(prev => prev.map((s, i) => i === cardIndex ? updater(s) : s));
    };

    setState(prev => ({
        ...prev,
        currentIndex: targetIndex,
        showAnswer: false, // Always reset to question view
    }));
  }, [flashcards]);

  const handleCopy = useCallback((auxIndex: number) => {
    if (flashcards.length === 0) return;
    setAuxCardStates(prev => prev.map((state, i) =>
      i === auxIndex
        ? { ...state, currentIndex: mainCardState.currentIndex, showAnswer: false }
        : state
    ));
  }, [mainCardState.currentIndex, flashcards.length]);

  const mainCard = useMemo(() => (
    <Card
      cardState={mainCardState}
      allFlashcards={flashcards}
      fontSize={fontSize}
      isMain
      onCardClick={createCardClickHandler(true)}
      onPlayAudio={createAudioHandler(true)}
      onNumberChange={createNumberChangeHandler(true)}
      onPrev={handlePrevState}
      onNext={handleNextState}
    />
  ), [mainCardState, flashcards, fontSize, createCardClickHandler, createAudioHandler, createNumberChangeHandler, handlePrevState, handleNextState]);

  return (
    <div className="app-container">
        <div className="main-area-container">
          <div 
            className="main-card-wrapper" 
            onWheel={flashcards.length > 0 ? handleMainCardWheel : undefined}
            onTouchStart={flashcards.length > 0 ? handleTouchStart : undefined}
            onTouchEnd={flashcards.length > 0 ? handleMainCardTouchEnd : undefined}
          >
            {flashcards.length > 0 ? mainCard : (
                <div className="card main-card">
                    <div className="placeholder">Upload a file (CSV, TXT, or Excel) to begin.</div>
                </div>
            )}
          </div>
          <div className="main-card-side-controls">
              <label htmlFor="file-upload" className="file-input-label">
                Upload Flashcard File
              </label>
              <input id="file-upload" type="file" accept=".txt,.csv,.xlsx,.xls" onChange={handleFileChange} style={{ display: 'none' }}/>
              <div className="font-size-controls">
                  <button className="control-button" title="Decrease font size" aria-label="Decrease font size" onClick={() => handleFontSizeChange('decrease')}>-</button>
                  <span className="font-size-display">{fontSize}px</span>
                  <button className="control-button" title="Increase font size" aria-label="Increase font size" onClick={() => handleFontSizeChange('increase')}>+</button>
              </div>
          </div>
        </div>
        {flashcards.length > 0 && (
            <div className="aux-cards-grid">
              {auxCardStates.map((state, index) => (
                <div 
                  key={index} 
                  className={`card-wrapper ${index >= 16 ? 'bottom-row-wrapper' : ''}`}
                  onWheel={createAuxCardWheelHandler(index)}
                  onTouchStart={flashcards.length > 0 ? handleTouchStart : undefined}
                  onTouchEnd={flashcards.length > 0 ? createAuxCardTouchEndHandler(index) : undefined}
                >
                  <Card
                    cardState={state}
                    allFlashcards={flashcards}
                    fontSize={fontSize}
                    isHighlighted={highlightedAuxCards.has(index)}
                    onCardClick={createCardClickHandler(false, index)}
                    onPlayAudio={createAudioHandler(false, index)}
                    onCopy={() => handleCopy(index)}
                    onNumberChange={createNumberChangeHandler(false, index)}
                    onPrev={() => handleAuxPrevState(index)}
                    onNext={() => handleAuxNextState(index)}
                  />
                </div>
              ))}
            </div>
        )}
    </div>
  );
};

const container = document.getElementById('root');
if (container) {
  createRoot(container).render(<App />);
}