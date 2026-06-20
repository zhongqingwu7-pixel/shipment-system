/**
 * 企业发货管理系统 - 前端通用脚本
 */

function showToast(type, message) {
    const container = document.getElementById('toastContainer');
    const bgClass = {
        'success': 'bg-success text-white',
        'danger': 'bg-danger text-white',
        'warning': 'bg-warning',
        'info': 'bg-info text-white',
    }[type] || 'bg-dark text-white';

    const toast = document.createElement('div');
    toast.className = `toast toast-custom align-items-center ${bgClass} border-0`;
    toast.role = 'alert';
    toast.innerHTML = `
        <div class="d-flex">
            <div class="toast-body">
                ${message}
            </div>
            <button type="button" class="btn-close btn-close-white me-2 m-auto" data-bs-dismiss="toast"></button>
        </div>
    `;
    container.appendChild(toast);

    const bsToast = new bootstrap.Toast(toast, { delay: 4000 });
    bsToast.show();

    toast.addEventListener('hidden.bs.toast', () => toast.remove());
}

document.addEventListener('DOMContentLoaded', function() {
    const tooltipTriggerList = [].slice.call(document.querySelectorAll('[data-bs-toggle="tooltip"]'));
    tooltipTriggerList.map(el => new bootstrap.Tooltip(el));
});

function formatMoney(val) {
    return '¥' + parseFloat(val || 0).toFixed(2);
}

function getFormData(formElement) {
    const data = {};
    const fd = new FormData(formElement);
    for (let [key, val] of fd.entries()) {
        data[key] = val;
    }
    return data;
}
