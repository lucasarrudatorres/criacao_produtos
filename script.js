// Sidebar toggle
document.addEventListener('DOMContentLoaded', () => {
    const sidebar = document.getElementById('sidebar');
    const mainContent = document.querySelector('.main-content');
    
    // Toggle sidebar on small screens
    window.addEventListener('resize', () => {
        if (window.innerWidth <= 768) {
            sidebar.classList.add('collapsed');
            mainContent.classList.add('expanded');
        } else {
            sidebar.classList.remove('collapsed');
            mainContent.classList.remove('expanded');
        }
    });

    // Load products
    loadProducts();

    // Product form submission
    document.getElementById('productForm').addEventListener('submit', async (e) => {
        e.preventDefault();
        const data = {
            sku: document.getElementById('sku').value,
            parent_sku: document.getElementById('parentSku').value,
            title: document.getElementById('title').value,
            description: document.getElementById('description').value,
            attributes: document.getElementById('attributes').value,
            category: document.getElementById('category').value
        };
        const response = await fetch('/api/products', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify(data)
        });
        if (response.ok) {
            loadProducts();
            e.target.reset();
        }
    });
});

async function loadProducts() {
    const response = await fetch('/api/products');
    const products = await response.json();
    const tbody = document.querySelector('#productsTable tbody');
    tbody.innerHTML = '';
    products.forEach(product => {
        const row = `<tr>
            <td>${product.sku}</td>
            <td>${product.title}</td>
            <td>${product.description}</td>
            <td>${product.category}</td>
            <td><button class="btn btn-sm btn-info" onclick="showModal('${product.sku}')">View</button></td>
        </tr>`;
        tbody.innerHTML += row;
    });
}

function showModal(sku) {
    // Fetch and display product details in modal (simplified)
    document.getElementById('modalBody').innerHTML = `<p>Details for SKU: ${sku}</p>`;
    new bootstrap.Modal(document.getElementById('productModal')).show();
}