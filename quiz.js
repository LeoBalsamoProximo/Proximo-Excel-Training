/**
 * Excel Mastery - Quiz Engine
 * Handles quiz functionality, scoring, and feedback
 */

// ========================================
// Quiz Data
// ========================================

const quizData = {
    beginner: {
        title: 'Beginner Quiz',
        questions: [
            {
                question: 'Which keyboard shortcut opens the Format Cells dialog in Excel?',
                options: ['Ctrl+F', 'Ctrl+1', 'Ctrl+Shift+F', 'Alt+F'],
                correct: 1,
                explanation: 'Ctrl+1 is the keyboard shortcut to open the Format Cells dialog, where you can access all formatting options.'
            },
            {
                question: 'What does the "Merge & Center" feature do?',
                options: [
                    'Copies cell content to multiple cells',
                    'Combines multiple cells into one and centers the content',
                    'Centers text within a single cell',
                    'Merges two spreadsheets together'
                ],
                correct: 1,
                explanation: 'Merge & Center combines the selected cells into one larger cell and centers the content horizontally within it.'
            },
            {
                question: 'To freeze the top row so it stays visible while scrolling, which cell should you select before clicking Freeze Panes?',
                options: ['A1', 'A2', 'B1', 'Any cell in row 1'],
                correct: 1,
                explanation: 'Select cell A2 (or any cell in row 2) before clicking Freeze Panes. Everything above the selected cell will be frozen.'
            },
            {
                question: 'Which button in the Home tab adds a background color to selected cells?',
                options: ['Font Color (A with colored line)', 'Fill Color (paint bucket)', 'Border button', 'Highlight button'],
                correct: 1,
                explanation: 'The Fill Color button (paint bucket icon) is used to add background colors to cells.'
            },
            {
                question: 'If you enter "0.25" in a cell and format it as Percentage, what will be displayed?',
                options: ['0.25%', '25%', '2.5%', '250%'],
                correct: 1,
                explanation: 'When formatted as percentage, Excel multiplies by 100 and adds the % sign. So 0.25 becomes 25%.'
            }
        ]
    },
    intermediate: {
        title: 'Intermediate Quiz',
        questions: [
            {
                question: 'What is the correct syntax for the SUM function?',
                options: [
                    '=SUM[A1:A10]',
                    '=SUM(A1-A10)',
                    '=SUM(A1:A10)',
                    '=SUM A1:A10'
                ],
                correct: 2,
                explanation: 'The correct syntax uses parentheses and a colon to define the range: =SUM(A1:A10)'
            },
            {
                question: 'In the formula =10+5*2, what is the result?',
                options: ['30', '20', '25', '17'],
                correct: 1,
                explanation: 'Following order of operations, multiplication happens first: 5*2=10, then 10+10=20. Use parentheses =(10+5)*2 to get 30.'
            },
            {
                question: 'What does SUMIF do differently from SUM?',
                options: [
                    'SUMIF adds numbers faster',
                    'SUMIF only adds values that meet a specified condition',
                    'SUMIF can add text values',
                    'SUMIF rounds the result automatically'
                ],
                correct: 1,
                explanation: 'SUMIF adds only the values that match a criteria you specify, like summing sales only for a specific region.'
            },
            {
                question: 'Which feature would you use to create a dropdown list of options in a cell?',
                options: ['Conditional Formatting', 'Data Validation', 'Filter', 'Sort'],
                correct: 1,
                explanation: 'Data Validation with the "List" option creates dropdown lists that restrict cell input to predefined options.'
            },
            {
                question: 'Conditional formatting can automatically do which of the following?',
                options: [
                    'Delete duplicate values',
                    'Sort data alphabetically',
                    'Change cell colors based on values',
                    'Create formulas'
                ],
                correct: 2,
                explanation: 'Conditional formatting changes cell appearance (colors, icons, bars) automatically based on cell values or conditions.'
            },
            {
                question: 'What does the AVERAGE function ignore when calculating?',
                options: [
                    'Cells containing zero',
                    'Text and empty cells',
                    'Negative numbers',
                    'The largest value'
                ],
                correct: 1,
                explanation: 'AVERAGE ignores text and empty cells in its calculation. Cells with 0 are included, which can affect your average.'
            }
        ]
    },
    advanced: {
        title: 'Advanced Quiz',
        questions: [
            {
                question: 'What is a key advantage of XLOOKUP over VLOOKUP?',
                options: [
                    'XLOOKUP is faster',
                    'XLOOKUP can look to the left (return column can be before lookup column)',
                    'XLOOKUP works with numbers only',
                    'XLOOKUP was available in earlier Excel versions'
                ],
                correct: 1,
                explanation: 'Unlike VLOOKUP which can only return values to the right, XLOOKUP can return values from any column, including those to the left of the lookup column.'
            },
            {
                question: 'In SUMIFS, where does the sum_range argument appear?',
                options: [
                    'Last',
                    'After each criteria pair',
                    'First',
                    'It\'s optional'
                ],
                correct: 2,
                explanation: 'In SUMIFS, the sum_range comes FIRST: =SUMIFS(sum_range, criteria_range1, criteria1, ...). This is opposite to SUMIF where sum_range is last.'
            },
            {
                question: 'In the IFS function, what happens when multiple conditions are TRUE?',
                options: [
                    'All matching values are returned',
                    'An error occurs',
                    'Only the first TRUE condition\'s value is returned',
                    'The last TRUE condition\'s value is returned'
                ],
                correct: 2,
                explanation: 'IFS returns the value for the FIRST condition that evaluates to TRUE and stops checking further conditions. Order matters!'
            },
            {
                question: 'How do you specify a "default" or "else" value in an IFS function?',
                options: [
                    'Use ELSE as the last condition',
                    'Use TRUE as the last condition',
                    'Leave the last value blank',
                    'IFS doesn\'t support default values'
                ],
                correct: 1,
                explanation: 'Use TRUE as the final condition: =IFS(condition1, value1, ..., TRUE, "default"). TRUE always evaluates as true, catching all remaining cases.'
            },
            {
                question: 'What is the result of =AVERAGEIF(A1:A5, ">10") if A1:A5 contains 5, 15, 8, 20, 12?',
                options: ['12', '15.67', '47', '9.4'],
                correct: 1,
                explanation: 'AVERAGEIF averages only values greater than 10: (15+20+12)/3 = 47/3 = 15.67 (rounded). Values 5 and 8 are excluded.'
            }
        ]
    }
};

// ========================================
// Quiz State
// ========================================

let currentQuiz = null;
let currentQuestion = 0;
let score = 0;
let answered = false;
let selectedOption = null;

// ========================================
// Quiz Functions
// ========================================

/**
 * Start a quiz for the specified level
 * @param {string} level - The quiz level (beginner, intermediate, advanced)
 */
function startQuiz(level) {
    currentQuiz = quizData[level];
    currentQuestion = 0;
    score = 0;
    answered = false;
    selectedOption = null;

    renderQuestion();
}

/**
 * Render the current question
 */
function renderQuestion() {
    const quizContent = document.getElementById('quiz-content');
    const question = currentQuiz.questions[currentQuestion];
    const totalQuestions = currentQuiz.questions.length;
    const progress = ((currentQuestion) / totalQuestions) * 100;

    // Update progress bar
    const progressFill = document.querySelector('.quiz-progress-fill');
    if (progressFill) {
        progressFill.style.width = `${progress}%`;
    }

    // Update progress text
    const progressText = document.querySelector('.quiz-progress');
    if (progressText) {
        progressText.textContent = `Question ${currentQuestion + 1} of ${totalQuestions}`;
    }

    // Build question HTML
    const optionLetters = ['A', 'B', 'C', 'D'];
    const optionsHtml = question.options.map((option, index) => `
        <div class="quiz-option" onclick="selectOption(${index})" data-index="${index}">
            <span class="option-letter">${optionLetters[index]}</span>
            <span class="option-text">${option}</span>
        </div>
    `).join('');

    quizContent.innerHTML = `
        <div class="quiz-question">${question.question}</div>
        <div class="quiz-options">
            ${optionsHtml}
        </div>
        <div class="quiz-feedback" id="quiz-feedback"></div>
        <div class="quiz-actions">
            <button class="btn btn-secondary" onclick="restartQuiz()" id="restart-btn" style="display: none;">
                Restart Quiz
            </button>
            <button class="btn btn-primary" onclick="nextQuestion()" id="next-btn" disabled>
                ${currentQuestion === totalQuestions - 1 ? 'See Results' : 'Next Question'}
            </button>
        </div>
    `;

    answered = false;
    selectedOption = null;
}

/**
 * Handle option selection
 * @param {number} index - The index of the selected option
 */
function selectOption(index) {
    if (answered) return;

    const options = document.querySelectorAll('.quiz-option');
    const question = currentQuiz.questions[currentQuestion];

    // Remove previous selection
    options.forEach(opt => opt.classList.remove('selected'));

    // Add selection to clicked option
    options[index].classList.add('selected');
    selectedOption = index;

    // Check answer
    answered = true;
    const isCorrect = index === question.correct;

    if (isCorrect) {
        score++;
        options[index].classList.add('correct');
    } else {
        options[index].classList.add('incorrect');
        options[question.correct].classList.add('correct');
    }

    // Disable all options
    options.forEach(opt => opt.classList.add('disabled'));

    // Show feedback
    const feedback = document.getElementById('quiz-feedback');
    feedback.className = `quiz-feedback show ${isCorrect ? 'correct' : 'incorrect'}`;
    feedback.innerHTML = `
        <strong>${isCorrect ? '✓ Correct!' : '✗ Incorrect'}</strong>
        <p>${question.explanation}</p>
    `;

    // Enable next button
    document.getElementById('next-btn').disabled = false;
}

/**
 * Move to the next question or show results
 */
function nextQuestion() {
    if (!answered) return;

    currentQuestion++;

    if (currentQuestion >= currentQuiz.questions.length) {
        showResults();
    } else {
        renderQuestion();
    }
}

/**
 * Show quiz results
 */
function showResults() {
    const quizContent = document.getElementById('quiz-content');
    const totalQuestions = currentQuiz.questions.length;
    const percentage = Math.round((score / totalQuestions) * 100);

    // Update progress bar to 100%
    const progressFill = document.querySelector('.quiz-progress-fill');
    if (progressFill) {
        progressFill.style.width = '100%';
    }

    const progressText = document.querySelector('.quiz-progress');
    if (progressText) {
        progressText.textContent = 'Quiz Complete!';
    }

    // Determine message based on score
    let icon, message;
    if (percentage >= 80) {
        icon = '🏆';
        message = 'Excellent work! You have a strong understanding of these concepts.';
    } else if (percentage >= 60) {
        icon = '👍';
        message = 'Good job! Review the topics you missed and try again.';
    } else {
        icon = '📚';
        message = 'Keep learning! Review the modules and take the quiz again.';
    }

    quizContent.innerHTML = `
        <div class="quiz-results">
            <div class="results-icon">${icon}</div>
            <h3 class="results-title">Quiz Complete!</h3>
            <div class="results-score">${score}/${totalQuestions}</div>
            <p class="results-message">${message}</p>
            <p style="color: var(--color-muted); margin-bottom: 20px;">You scored ${percentage}%</p>
            <div class="results-actions">
                <button class="btn btn-secondary" onclick="restartQuiz()">Try Again</button>
                <button class="btn btn-primary" onclick="reviewQuiz()">Review Answers</button>
            </div>
        </div>
    `;
}

/**
 * Restart the current quiz
 */
function restartQuiz() {
    const quizStart = document.getElementById('quiz-start');
    if (quizStart) {
        // Show start screen again
        const quizContent = document.getElementById('quiz-content');
        quizContent.innerHTML = `
            <div class="quiz-start" id="quiz-start">
                <h3>Ready to Test Your Knowledge?</h3>
                <p>Take this quiz to see how well you've learned the ${currentQuiz.title.toLowerCase().replace(' quiz', '')} Excel concepts.</p>
                <div class="quiz-info">
                    <div class="quiz-info-item">
                        <span class="number">${currentQuiz.questions.length}</span>
                        <span class="label">Questions</span>
                    </div>
                    <div class="quiz-info-item">
                        <span class="number">∞</span>
                        <span class="label">Attempts</span>
                    </div>
                </div>
                <button class="btn btn-primary" onclick="startQuiz('${Object.keys(quizData).find(key => quizData[key] === currentQuiz)}')">Start Quiz</button>
            </div>
        `;

        // Reset progress bar
        const progressFill = document.querySelector('.quiz-progress-fill');
        if (progressFill) {
            progressFill.style.width = '0%';
        }

        const progressText = document.querySelector('.quiz-progress');
        if (progressText) {
            progressText.textContent = 'Test your knowledge';
        }
    }
}

/**
 * Review all quiz answers
 */
function reviewQuiz() {
    const quizContent = document.getElementById('quiz-content');
    const optionLetters = ['A', 'B', 'C', 'D'];

    let reviewHtml = '<div class="quiz-review"><h3 style="margin-bottom: 20px;">Answer Review</h3>';

    currentQuiz.questions.forEach((question, qIndex) => {
        reviewHtml += `
            <div style="margin-bottom: 30px; padding-bottom: 20px; border-bottom: 1px solid var(--color-border);">
                <p style="font-weight: 600; margin-bottom: 15px;">
                    ${qIndex + 1}. ${question.question}
                </p>
                <div style="margin-left: 20px;">
                    ${question.options.map((option, oIndex) => {
                        let style = 'padding: 8px 12px; margin: 5px 0; border-radius: 5px;';
                        if (oIndex === question.correct) {
                            style += 'background: var(--color-success-light); color: var(--color-success);';
                        }
                        return `<div style="${style}">
                            <strong>${optionLetters[oIndex]}.</strong> ${option}
                            ${oIndex === question.correct ? ' ✓' : ''}
                        </div>`;
                    }).join('')}
                </div>
                <p style="margin-top: 10px; color: var(--color-text-light); font-size: 14px;">
                    <em>${question.explanation}</em>
                </p>
            </div>
        `;
    });

    reviewHtml += `
        <div class="results-actions">
            <button class="btn btn-secondary" onclick="restartQuiz()">Try Again</button>
            <button class="btn btn-primary" onclick="window.scrollTo({top: 0, behavior: 'smooth'})">Back to Top</button>
        </div>
    </div>`;

    quizContent.innerHTML = reviewHtml;
}

// ========================================
// Initialize Quiz on Page Load
// ========================================

document.addEventListener('DOMContentLoaded', function() {
    // Quiz is initialized when user clicks "Start Quiz" button
    // No automatic initialization needed
});
