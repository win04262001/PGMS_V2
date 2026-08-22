document.addEventListener('DOMContentLoaded', function() {
  const rows = document.querySelectorAll('table tbody tr');
  rows.forEach(row => {
    row.addEventListener('mouseenter', () => {
      row.classList.add('shadow-sm');
    });
    row.addEventListener('mouseleave', () => {
      row.classList.remove('shadow-sm');
    });
  });

  const sidebar = document.getElementById('sidebar');
  const sidebarToggle = document.getElementById('sidebarToggle');
  const mobileToggle = document.getElementById('mobileToggle');
  const sidebarOverlay = document.getElementById('sidebarOverlay');
  const themeToggle = document.getElementById('themeToggle');

  const applyTheme = (theme) => {
    document.body.setAttribute('data-theme', theme);
    if (themeToggle) {
      themeToggle.textContent = theme === 'dark' ? '☀️' : '🌙';
      themeToggle.setAttribute('aria-label', theme === 'dark' ? 'Switch to light mode' : 'Switch to dark mode');
    }
    localStorage.setItem('pgms-theme', theme);
  };

  const savedTheme = localStorage.getItem('pgms-theme') || 'light';
  applyTheme(savedTheme);

  if (themeToggle) {
    themeToggle.addEventListener('click', () => {
      const nextTheme = document.body.getAttribute('data-theme') === 'dark' ? 'light' : 'dark';
      applyTheme(nextTheme);
    });
  }

  const toggleSidebar = (force) => {
    if (!sidebar) return;
    if (window.innerWidth <= 992) {
      // Mobile: toggle 'open' class
      const shouldOpen = typeof force === 'boolean' ? force : !sidebar.classList.contains('open');
      sidebar.classList.toggle('open', shouldOpen);
      sidebarOverlay?.classList.toggle('show', shouldOpen);
    } else {
      // Desktop: toggle 'collapsed' class
      const isCurrentlyCollapsed = sidebar.classList.contains('collapsed');
      const shouldCollapse = typeof force === 'boolean' ? !force : !isCurrentlyCollapsed;
      sidebar.classList.toggle('collapsed', shouldCollapse);
    }
  };

  sidebarToggle?.addEventListener('click', () => toggleSidebar());
  mobileToggle?.addEventListener('click', () => toggleSidebar(true));
  sidebarOverlay?.addEventListener('click', () => toggleSidebar(false));

  window.addEventListener('resize', () => {
    if (window.innerWidth > 992) {
      sidebar?.classList.remove('open');
      sidebarOverlay?.classList.remove('show');
    }
  });
});
