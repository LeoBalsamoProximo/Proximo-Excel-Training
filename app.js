/**
 * Excel Mastery - Main Application JavaScript
 * Handles navigation, accordions, and UI interactions
 */

// ========================================
// Mobile Navigation
// ========================================

document.addEventListener('DOMContentLoaded', function() {
    const mobileMenuBtn = document.querySelector('.mobile-menu-btn');
    const navMenu = document.querySelector('.nav-menu');

    if (mobileMenuBtn && navMenu) {
        mobileMenuBtn.addEventListener('click', function() {
            this.classList.toggle('active');
            navMenu.classList.toggle('active');
        });

        // Close menu when clicking on a nav link
        const navLinks = document.querySelectorAll('.nav-link');
        navLinks.forEach(link => {
            link.addEventListener('click', function() {
                mobileMenuBtn.classList.remove('active');
                navMenu.classList.remove('active');
            });
        });

        // Close menu when clicking outside
        document.addEventListener('click', function(e) {
            if (!mobileMenuBtn.contains(e.target) && !navMenu.contains(e.target)) {
                mobileMenuBtn.classList.remove('active');
                navMenu.classList.remove('active');
            }
        });
    }
});

// ========================================
// Module Accordion
// ========================================

/**
 * Toggle module accordion open/closed
 * @param {string} moduleId - The ID of the module to toggle
 */
function toggleModule(moduleId) {
    const module = document.getElementById(moduleId);
    if (!module) return;

    const isActive = module.classList.contains('active');

    // Close all modules first (optional: for single-open accordion)
    // Uncomment the following lines for single-open behavior:
    // const allModules = document.querySelectorAll('.module-card');
    // allModules.forEach(m => m.classList.remove('active'));

    // Toggle the clicked module
    if (isActive) {
        module.classList.remove('active');
    } else {
        module.classList.add('active');
    }
}

// ========================================
// Smooth Scrolling
// ========================================

document.addEventListener('DOMContentLoaded', function() {
    // Handle smooth scrolling for anchor links
    const anchorLinks = document.querySelectorAll('a[href^="#"]');

    anchorLinks.forEach(link => {
        link.addEventListener('click', function(e) {
            const href = this.getAttribute('href');

            // Skip if it's just "#"
            if (href === '#') return;

            const target = document.querySelector(href);
            if (target) {
                e.preventDefault();

                const navbarHeight = document.querySelector('.navbar')?.offsetHeight || 0;
                const targetPosition = target.getBoundingClientRect().top + window.pageYOffset - navbarHeight - 20;

                window.scrollTo({
                    top: targetPosition,
                    behavior: 'smooth'
                });
            }
        });
    });
});

// ========================================
// Scroll to Top on Page Load
// ========================================

window.addEventListener('load', function() {
    // Scroll to top on page load (for consistency)
    if (window.location.hash === '') {
        window.scrollTo(0, 0);
    }
});

// ========================================
// Active Navigation Link Highlighting
// ========================================

document.addEventListener('DOMContentLoaded', function() {
    const currentPath = window.location.pathname;
    const navLinks = document.querySelectorAll('.nav-link');

    navLinks.forEach(link => {
        const linkPath = link.getAttribute('href');

        // Check if this link matches the current page
        if (currentPath.endsWith(linkPath) ||
            (linkPath.includes('index.html') && (currentPath.endsWith('/') || currentPath.endsWith('index.html')))) {
            link.classList.add('active');
        } else {
            // Don't remove active class if it's set in HTML
            // This is handled by the HTML itself
        }
    });
});

// ========================================
// Intersection Observer for Animations
// ========================================

document.addEventListener('DOMContentLoaded', function() {
    // Animate elements when they come into view
    const observerOptions = {
        root: null,
        rootMargin: '0px',
        threshold: 0.1
    };

    const observer = new IntersectionObserver((entries) => {
        entries.forEach(entry => {
            if (entry.isIntersecting) {
                entry.target.classList.add('visible');
                observer.unobserve(entry.target);
            }
        });
    }, observerOptions);

    // Observe elements with animation classes
    const animatedElements = document.querySelectorAll('.level-card, .feature-card, .module-card');
    animatedElements.forEach(el => {
        el.style.opacity = '0';
        el.style.transform = 'translateY(20px)';
        el.style.transition = 'opacity 0.5s ease, transform 0.5s ease';
        observer.observe(el);
    });
});

// Add visible state styles
document.addEventListener('DOMContentLoaded', function() {
    const style = document.createElement('style');
    style.textContent = `
        .level-card.visible,
        .feature-card.visible,
        .module-card.visible {
            opacity: 1 !important;
            transform: translateY(0) !important;
        }
    `;
    document.head.appendChild(style);
});

// ========================================
// Keyboard Navigation
// ========================================

document.addEventListener('keydown', function(e) {
    // Handle Escape key to close mobile menu
    if (e.key === 'Escape') {
        const mobileMenuBtn = document.querySelector('.mobile-menu-btn');
        const navMenu = document.querySelector('.nav-menu');

        if (mobileMenuBtn && navMenu) {
            mobileMenuBtn.classList.remove('active');
            navMenu.classList.remove('active');
        }
    }
});

// ========================================
// Module Deep Linking
// ========================================

document.addEventListener('DOMContentLoaded', function() {
    // Open module if URL has hash
    const hash = window.location.hash;
    if (hash && hash.startsWith('#module-')) {
        const moduleId = hash.substring(1);
        const module = document.getElementById(moduleId);
        if (module) {
            module.classList.add('active');

            // Scroll to module after a brief delay
            setTimeout(() => {
                const navbarHeight = document.querySelector('.navbar')?.offsetHeight || 0;
                const moduleTop = module.getBoundingClientRect().top + window.pageYOffset - navbarHeight - 20;
                window.scrollTo({
                    top: moduleTop,
                    behavior: 'smooth'
                });
            }, 100);
        }
    }
});

// ========================================
// Utility Functions
// ========================================

/**
 * Debounce function to limit rate of function calls
 * @param {Function} func - Function to debounce
 * @param {number} wait - Wait time in milliseconds
 * @returns {Function} Debounced function
 */
function debounce(func, wait) {
    let timeout;
    return function executedFunction(...args) {
        const later = () => {
            clearTimeout(timeout);
            func(...args);
        };
        clearTimeout(timeout);
        timeout = setTimeout(later, wait);
    };
}

/**
 * Format number with commas
 * @param {number} num - Number to format
 * @returns {string} Formatted number string
 */
function formatNumber(num) {
    return num.toString().replace(/\B(?=(\d{3})+(?!\d))/g, ',');
}

// ========================================
// Print Functionality
// ========================================

/**
 * Print current module content
 * @param {string} moduleId - The ID of the module to print
 */
function printModule(moduleId) {
    const module = document.getElementById(moduleId);
    if (!module) return;

    const printWindow = window.open('', '_blank');
    const moduleContent = module.querySelector('.module-content');
    const moduleTitle = module.querySelector('.module-title').textContent;

    printWindow.document.write(`
        <!DOCTYPE html>
        <html>
        <head>
            <title>${moduleTitle} - Excel Mastery</title>
            <style>
                body { font-family: Arial, sans-serif; padding: 20px; line-height: 1.6; }
                h1 { color: #2563EB; }
                .step { margin: 15px 0; padding: 10px; background: #f5f5f5; border-radius: 5px; }
                .tips-box { background: #DBEAFE; padding: 15px; border-radius: 5px; margin: 20px 0; }
                table { border-collapse: collapse; width: 100%; margin: 20px 0; }
                th, td { border: 1px solid #ddd; padding: 8px; text-align: left; }
                th { background: #f0f0f0; }
                @media print { .no-print { display: none; } }
            </style>
        </head>
        <body>
            <h1>${moduleTitle}</h1>
            ${moduleContent.innerHTML}
        </body>
        </html>
    `);

    printWindow.document.close();
    printWindow.print();
}

// ========================================
// Console Welcome Message
// ========================================

console.log(
    '%c Excel Mastery %c Learn Excel from Beginner to Advanced ',
    'background: #2563EB; color: white; font-size: 16px; padding: 5px 10px; border-radius: 5px 0 0 5px;',
    'background: #1F2937; color: white; font-size: 16px; padding: 5px 10px; border-radius: 0 5px 5px 0;'
);
