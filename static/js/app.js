/**
 * 自动填表小助手 - 前端交互脚本
 * 处理主题切换、提示、动画等交互
 */

// ============================================
// 1. 主题切换（亮色/暗色/跟随系统）
// ============================================
(function initTheme() {
    const toggle = document.getElementById('themeToggle');
    const icon = document.getElementById('themeIcon');

    // 从 localStorage 读取已保存的主题
    const savedTheme = localStorage.getItem('theme');

    function applyTheme(theme) {
        if (theme === 'dark') {
            document.documentElement.setAttribute('data-bs-theme', 'dark');
            icon.className = 'bi bi-moon-fill';
        } else {
            document.documentElement.setAttribute('data-bs-theme', 'light');
            icon.className = 'bi bi-sun-fill';
        }
        localStorage.setItem('theme', theme);
    }

    if (savedTheme) {
        applyTheme(savedTheme);
    } else {
        // 跟随系统偏好
        const prefersDark = window.matchMedia('(prefers-color-scheme: dark)').matches;
        applyTheme(prefersDark ? 'dark' : 'light');
    }

    // 切换按钮点击事件
    toggle && toggle.addEventListener('click', function() {
        const current = document.documentElement.getAttribute('data-bs-theme');
        applyTheme(current === 'dark' ? 'light' : 'dark');
    });

    // 监听系统主题变化
    window.matchMedia('(prefers-color-scheme: dark)').addEventListener('change', function(e) {
        if (!localStorage.getItem('theme')) {
            applyTheme(e.matches ? 'dark' : 'light');
        }
    });
})();


// ============================================
// 2. Toast 提示消息
// ============================================
function showToast(type, message, duration = 4000) {
    // 移除已有的 toast
    const existing = document.querySelector('.toast-container');
    if (existing) existing.remove();

    // 创建容器
    const container = document.createElement('div');
    container.className = 'toast-container position-fixed top-0 end-0 p-3';
    container.style.zIndex = '9999';
    container.style.pointerEvents = 'none';

    const icons = {
        success: 'bi-check-circle-fill',
        danger: 'bi-x-circle-fill',
        warning: 'bi-exclamation-triangle-fill',
        info: 'bi-info-circle-fill',
    };

    const colors = {
        success: '#059669',
        danger: '#dc2626',
        warning: '#d97706',
        info: '#0891b2',
    };

    const bgColors = {
        success: '#ecfdf5',
        danger: '#fef2f2',
        warning: '#fffbeb',
        info: '#ecfeff',
    };

    const toast = document.createElement('div');
    toast.className = 'toast show';
    toast.setAttribute('role', 'alert');
    toast.style.cssText = `
        pointer-events: auto;
        display: flex;
        align-items: center;
        gap: 0.75rem;
        padding: 0.9rem 1.2rem;
        background: ${bgColors[type] || bgColors.info};
        color: ${colors[type] || colors.info};
        border-radius: 12px;
        box-shadow: 0 10px 25px rgba(0,0,0,0.15);
        font-weight: 600;
        font-size: 0.9rem;
        max-width: 360px;
        margin-bottom: 0.5rem;
        border: 1px solid ${colors[type]}22;
        animation: toastIn 0.3s ease;
    `;

    toast.innerHTML = `
        <i class="bi ${icons[type] || icons.info}" style="font-size:1.2rem; flex-shrink:0;"></i>
        <span>${escapeHtml(message)}</span>
    `;

    container.appendChild(toast);
    document.body.appendChild(container);

    // 自动消失
    setTimeout(() => {
        toast.style.animation = 'toastOut 0.3s ease forwards';
        setTimeout(() => container.remove(), 300);
    }, duration);
}

// HTML 转义（防 XSS）
function escapeHtml(text) {
    const div = document.createElement('div');
    div.textContent = text;
    return div.innerHTML;
}


// ============================================
// 3. Bootstrap Alert 自动消失
// ============================================
document.addEventListener('DOMContentLoaded', function() {
    const alerts = document.querySelectorAll('.alert:not(.alert-info-soft):not(.alert-success-soft):not(.alert-warning-soft):not(.alert-danger-soft)');
    alerts.forEach(function(alert) {
        // 已经是 dismissible 的由 Bootstrap 处理
        if (alert.classList.contains('alert-dismissible')) return;

        setTimeout(() => {
            if (alert.parentElement) {
                alert.style.transition = 'opacity 0.5s ease';
                alert.style.opacity = '0';
                setTimeout(() => alert.remove(), 500);
            }
        }, 5000);
    });
});


// ============================================
// 4. 入场动画（Intersection Observer）
// ============================================
document.addEventListener('DOMContentLoaded', function() {
    if (!('IntersectionObserver' in window)) return;

    const animatedElements = document.querySelectorAll(
        '.feature-card, .workflow-step, .info-card, .upload-card, .profile-section, .result-card'
    );

    const observer = new IntersectionObserver(function(entries) {
        entries.forEach(function(entry) {
            if (entry.isIntersecting) {
                entry.target.style.opacity = '1';
                entry.target.style.transform = 'translateY(0)';
                observer.unobserve(entry.target);
            }
        });
    }, {
        threshold: 0.1,
        rootMargin: '0px 0px -50px 0px'
    });

    animatedElements.forEach(function(el, i) {
        el.style.opacity = '0';
        el.style.transform = 'translateY(20px)';
        el.style.transition = `opacity 0.5s ease ${i * 0.05}s, transform 0.5s ease ${i * 0.05}s`;
        observer.observe(el);
    });
});


// ============================================
// 5. 平滑滚动
// ============================================
document.addEventListener('DOMContentLoaded', function() {
    document.querySelectorAll('a[href^="#"]').forEach(function(anchor) {
        anchor.addEventListener('click', function(e) {
            const target = document.querySelector(this.getAttribute('href'));
            if (target) {
                e.preventDefault();
                target.scrollIntoView({ behavior: 'smooth', block: 'start' });
            }
        });
    });
});


// ============================================
// 6. 表单验证增强
// ============================================
document.addEventListener('DOMContentLoaded', function() {
    // 必填字段样式增强
    const requiredInputs = document.querySelectorAll('input[required], textarea[required]');
    requiredInputs.forEach(function(input) {
        input.addEventListener('invalid', function(e) {
            this.classList.add('is-invalid');
        });
        input.addEventListener('input', function() {
            if (this.checkValidity()) {
                this.classList.remove('is-invalid');
                this.classList.add('is-valid');
            }
        });
    });

    // 表单提交前检查
    const forms = document.querySelectorAll('form[data-validate]');
    forms.forEach(function(form) {
        form.addEventListener('submit', function(e) {
            if (!form.checkValidity()) {
                e.preventDefault();
                e.stopPropagation();
                form.classList.add('was-validated');

                // 滚动到第一个无效字段
                const firstInvalid = form.querySelector(':invalid');
                if (firstInvalid) {
                    firstInvalid.scrollIntoView({ behavior: 'smooth', block: 'center' });
                    firstInvalid.focus();
                }
            }
        });
    });
});


// ============================================
// 7. 数字动画（统计数字）
// ============================================
document.addEventListener('DOMContentLoaded', function() {
    const statNums = document.querySelectorAll('.stat-num');

    const observer = new IntersectionObserver(function(entries) {
        entries.forEach(function(entry) {
            if (entry.isIntersecting) {
                animateNumber(entry.target);
                observer.unobserve(entry.target);
            }
        });
    }, { threshold: 0.5 });

    statNums.forEach(function(el) {
        observer.observe(el);
    });
});

function animateNumber(element) {
    const target = parseInt(element.textContent) || 0;
    const duration = 1000;
    const start = 0;
    const startTime = performance.now();

    function update(currentTime) {
        const elapsed = currentTime - startTime;
        const progress = Math.min(elapsed / duration, 1);
        const easeOut = 1 - Math.pow(1 - progress, 3); // cubic ease out
        const current = Math.floor(start + (target - start) * easeOut);
        element.textContent = current;

        if (progress < 1) {
            requestAnimationFrame(update);
        } else {
            element.textContent = target;
        }
    }

    requestAnimationFrame(update);
}


// ============================================
// 8. 工具函数
// ============================================

// 格式化文件大小
function formatFileSize(bytes) {
    if (bytes < 1024) return bytes + ' B';
    if (bytes < 1048576) return (bytes / 1024).toFixed(1) + ' KB';
    return (bytes / 1048576).toFixed(1) + ' MB';
}

// 防抖函数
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

// 复制到剪贴板
function copyToClipboard(text, successMsg) {
    if (navigator.clipboard && navigator.clipboard.writeText) {
        navigator.clipboard.writeText(text).then(() => {
            showToast('success', successMsg || '已复制到剪贴板');
        }).catch(() => {
            fallbackCopy(text, successMsg);
        });
    } else {
        fallbackCopy(text, successMsg);
    }
}

function fallbackCopy(text, successMsg) {
    const textarea = document.createElement('textarea');
    textarea.value = text;
    textarea.style.position = 'fixed';
    textarea.style.opacity = '0';
    document.body.appendChild(textarea);
    textarea.select();
    try {
        document.execCommand('copy');
        showToast('success', successMsg || '已复制到剪贴板');
    } catch (err) {
        showToast('danger', '复制失败，请手动复制');
    }
    document.body.removeChild(textarea);
}

// 确认删除
function confirmDelete(message) {
    return confirm(message || '确认删除？此操作不可恢复。');
}


// ============================================
// 9. CSS 动画关键帧（注入到页面）
// ============================================
(function injectAnimations() {
    if (document.getElementById('app-animations')) return;

    const style = document.createElement('style');
    style.id = 'app-animations';
    style.textContent = `
        @keyframes toastIn {
            from { opacity: 0; transform: translateX(20px); }
            to { opacity: 1; transform: translateX(0); }
        }
        @keyframes toastOut {
            from { opacity: 1; transform: translateX(0); }
            to { opacity: 0; transform: translateX(20px); }
        }
        @keyframes fadeIn {
            from { opacity: 0; }
            to { opacity: 1; }
        }
        @keyframes slideUp {
            from { opacity: 0; transform: translateY(10px); }
            to { opacity: 1; transform: translateY(0); }
        }
    `;
    document.head.appendChild(style);
})();


// ============================================
// 10. 导航栏滚动效果
// ============================================
document.addEventListener('DOMContentLoaded', function() {
    const nav = document.getElementById('mainNav');
    if (!nav) return;

    let lastScroll = 0;

    window.addEventListener('scroll', function() {
        const currentScroll = window.pageYOffset;

        if (currentScroll > 60) {
            nav.style.boxShadow = '0 4px 20px rgba(0,0,0,0.1)';
        } else {
            nav.style.boxShadow = '';
        }

        lastScroll = currentScroll;
    }, { passive: true });
});
