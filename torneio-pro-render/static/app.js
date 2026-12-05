/* ============================================================
   TorneioPro - app.js
   All client-side JavaScript (modals, AJAX, bracket enhancements)
   ============================================================ */

document.addEventListener('DOMContentLoaded', () => {
  // ============================================================
  // Modal handling (Bootstrap-like data-bs-* attributes)
  // ============================================================
  document.querySelectorAll('[data-bs-toggle="modal"]').forEach(trigger => {
    trigger.addEventListener('click', e => {
      e.preventDefault();
      const targetId = trigger.dataset.bsTarget;
      if (!targetId) return;
      const modal = document.querySelector(targetId);
      if (modal) {
        modal.classList.add('show');
        modal.style.display = 'flex';
        document.body.style.overflow = 'hidden';
        // Focus first input
        const input = modal.querySelector('input, select, textarea');
        if (input) setTimeout(() => input.focus(), 100);
      }
    });
  });

  document.querySelectorAll('[data-bs-dismiss="modal"]').forEach(btn => {
    btn.addEventListener('click', () => {
      const modal = btn.closest('.modal');
      if (modal) closeModal(modal);
    });
  });

  // Close modal on backdrop click
  document.querySelectorAll('.modal').forEach(modal => {
    modal.addEventListener('click', e => {
      if (e.target === modal) closeModal(modal);
    });
  });

  // Close modal on Escape key
  document.addEventListener('keydown', e => {
    if (e.key === 'Escape') {
      document.querySelectorAll('.modal.show').forEach(closeModal);
    }
  });

  function closeModal(modal) {
    modal.classList.remove('show');
    modal.style.display = 'none';
    document.body.style.overflow = '';
  }

  // ============================================================
  // Form confirmation for destructive actions
  // ============================================================
  document.querySelectorAll('form[data-confirm]').forEach(form => {
    form.addEventListener('submit', e => {
      const msg = form.dataset.confirm;
      if (!confirm(msg)) e.preventDefault();
    });
  });

  // ============================================================
  // Flash message auto-dismiss
  // ============================================================
  document.querySelectorAll('.flash').forEach(flash => {
    setTimeout(() => {
      flash.style.opacity = '0';
      flash.style.transform = 'translateX(100%)';
      setTimeout(() => flash.remove(), 300);
    }, 5000);
  });

  // ============================================================
  // Bracket: auto-submit score on Enter key
  // ============================================================
  document.querySelectorAll('.score-input input').forEach(input => {
    input.addEventListener('keydown', e => {
      if (e.key === 'Enter') {
        e.preventDefault();
        const matchId = input.dataset.match;
        submitScore(matchId);
      }
    });
  });

  // ============================================================
  // Team member management (AJAX)
  // ============================================================
  window.addMember = function(event, tournamentId, teamId) {
    event.preventDefault();
    const form = event.target;
    const formData = new FormData(form);
    fetch(`/tournament/${tournamentId}/team/${teamId}/member/add`, {
      method: 'POST',
      body: formData
    })
    .then(r => r.json())
    .then(data => {
      if (data.success) {
        const list = document.getElementById(`membersList${teamId}`);
        if (list) {
          const li = document.createElement('li');
          li.dataset.mid = data.member.id;
          li.innerHTML = `<span>${escapeHtml(data.member.name)} <small class="muted">(${escapeHtml(data.member.role)})</small></span><button class="btn btn-danger btn-sm" onclick="deleteMember(${tournamentId}, ${teamId}, ${data.member.id})">Remover</button>`;
          list.appendChild(li);
          form.reset();
        }
      } else {
        alert(data.error || 'Erro ao adicionar integrante');
      }
    })
    .catch(err => { console.error(err); alert('Erro de rede'); });
  };

  window.deleteMember = function(tournamentId, teamId, memberId) {
    if (!confirm('Remover este integrante?')) return;
    const csrf = document.querySelector('input[name="csrf_token"]')?.value || '';
    const formData = new FormData();
    if (csrf) formData.append('csrf_token', csrf);
    fetch(`/tournament/${tournamentId}/team/${teamId}/member/${memberId}/delete`, { method: 'POST', body: formData })
      .then(r => r.json())
      .then(data => {
        if (data.success) {
          const li = document.querySelector(`#membersList${teamId} [data-mid="${memberId}"]`);
          if (li) li.remove();
        }
      })
      .catch(err => { console.error(err); alert('Erro de rede'); });
  };

  // ============================================================
  // Bracket score submission
  // ============================================================
  window.submitScore = function(matchId) {
    const inputs = document.querySelectorAll(`input[data-match="${matchId}"]`);
    if (inputs.length < 2) return;
    const formData = new FormData();
    inputs.forEach((inp, idx) => {
      formData.append(`score${idx + 1}`, inp.value || 0);
    });
    // Add CSRF token
    const csrf = document.querySelector('input[name="csrf_token"]')?.value || '';
    if (csrf) formData.append('csrf_token', csrf);
    // tournament_id is in the page context - get from URL or data attribute
    const tournamentId = document.body.dataset.tournamentId || window.location.pathname.match(/\/tournament\/(\d+)/)?.[1];
    if (!tournamentId) return;
    // Use public route for public view, admin route for admin
  const isPublicView = document.body.dataset.isPublic === 'true';
  const url = isPublicView
    ? `/tournament/${tournamentId}/public/match/${matchId}/score`
    : `/tournament/${tournamentId}/match/${matchId}/score`;

  fetch(url, { method: 'POST', body: formData })
      .then(r => {
        if (r.ok) location.reload();
        else r.text().then(t => alert('Erro: ' + t));
      })
      .catch(err => { console.error(err); alert('Erro de rede'); });
  };

  // ============================================================
  // Utility: escape HTML
  // ============================================================
  function escapeHtml(text) {
    const div = document.createElement('div');
    div.textContent = text;
    return div.innerHTML;
  }

  // ============================================================
  // Bracket visualization enhancements
  // ============================================================
  function enhanceBrackets() {
    // Add connector lines between rounds (CSS-only approach with pseudo-elements)
    // This is handled by CSS, but we can add dynamic classes here if needed
    document.querySelectorAll('.bracket-match.finished .team-slot.winner').forEach(slot => {
      slot.style.borderLeft = '3px solid var(--color-success)';
    });
  }
  enhanceBrackets();

  // ============================================================
  // Auto-focus first input in forms
  // ============================================================
  document.querySelectorAll('form:not([novalidate])').forEach(form => {
    const firstInput = form.querySelector('input:not([type="hidden"]), select, textarea');
    if (firstInput) firstInput.focus();
  });

  // ============================================================
  // Select all text on click for score inputs
  // ============================================================
  document.querySelectorAll('.score-input input').forEach(input => {
    input.addEventListener('click', function() { this.select(); });
  });

  // ============================================================
  // Keyboard navigation for bracket matches
  // ============================================================
  document.querySelectorAll('.bracket-match').forEach(match => {
    match.addEventListener('keydown', e => {
      if (e.key === 'ArrowRight' || e.key === 'ArrowLeft') {
        e.preventDefault();
        const rounds = Array.from(document.querySelectorAll('.bracket-round'));
        const currentRound = match.closest('.bracket-round');
        const idx = rounds.indexOf(currentRound);
        const targetRound = rounds[idx + (e.key === 'ArrowRight' ? 1 : -1)];
        if (targetRound) {
          const firstMatch = targetRound.querySelector('.bracket-match');
          if (firstMatch) firstMatch.focus();
        }
      }
    });
    // Make focusable
    match.setAttribute('tabindex', '0');
  });
});


// ============================================================
// Guest team member management (add/remove rows)
// ============================================================
window.addMemberRow = function() {
  const container = document.getElementById('membersContainer');
  if (!container) {
    console.error('Container membersContainer não encontrado');
    return;
  }

  // Check member limit
  const maxAllowed = parseInt(container.dataset.maxAllowed) || 10;
  const currentRows = container.querySelectorAll('.member-row').length;
  if (currentRows >= maxAllowed) {
    alert(`Limite de ${maxAllowed} integrantes atingido para esta modalidade.`);
    const addBtn = document.getElementById('addMemberBtn');
    if (addBtn) addBtn.disabled = true;
    return;
  }

  const div = document.createElement('div');
  div.className = 'form-row member-row';
  div.innerHTML = `
    <div class="field flex-1"><label>Nome</label><input name="member_name[]" class="input" placeholder="Nome do integrante" required></div>
    <div class="field"><label>Função</label><select name="member_role[]" class="input"><option value="Jogador">Jogador</option><option value="Capitão">Capitão</option><option value="Técnico">Técnico</option><option value="Auxiliar">Auxiliar</option></select></div>
    <button type="button" class="btn btn-danger btn-sm remove-member" style="margin-top:1.5rem" onclick="this.closest('.member-row').remove(); checkMemberLimit();">Remover</button>
  `;
  container.appendChild(div);
  checkMemberLimit();
};

function checkMemberLimit() {
  const container = document.getElementById('membersContainer');
  if (!container) return;
  const maxAllowed = parseInt(container.dataset.maxAllowed) || 10;
  const currentRows = container.querySelectorAll('.member-row').length;
  const addBtn = document.getElementById('addMemberBtn');
  const msg = document.getElementById('memberLimitMsg');
  if (addBtn) addBtn.disabled = currentRows >= maxAllowed;
  if (msg) {
    if (currentRows >= maxAllowed) {
      msg.textContent = `Limite de ${maxAllowed} integrantes atingido. Remova um integrante para adicionar outro.`;
      msg.style.color = 'var(--color-danger)';
    } else {
      msg.textContent = `Dica: clique em "+ Adicionar Integrante" para mais linhas. Ao salvar, a lista será atualizada. (Limite: ${maxAllowed} integrantes)`;
      msg.style.color = '';
    }
  }
}

// Initialize limit check on page load
document.addEventListener('DOMContentLoaded', () => {
  checkMemberLimit();
});

// ============================================================
// Multi-class checkbox validation (min 2 selected)
// ============================================================
function updateMultiClassCount(gridId, countId) {
  const grid = document.getElementById(gridId);
  const countEl = document.getElementById(countId);
  if (!grid || !countEl) return;
  const checked = grid.querySelectorAll('input[type="checkbox"]:checked').length;
  countEl.querySelector('strong').textContent = checked;
  countEl.style.color = checked >= 2 ? 'var(--color-success)' : 'var(--color-danger)';
}

function validateMultiClassForm(form) {
  // Find all checkbox grids in the form
  const grids = form.querySelectorAll('.checkbox-grid[id]');
  for (const grid of grids) {
    const checked = grid.querySelectorAll('input[type="checkbox"]:checked').length;
    if (checked < 2) {
      alert('Selecione pelo menos 2 turmas para combinar.');
      grid.focus();
      return false;
    }
  }
  return true;
}

// ============================================================
// Registration: filter classes based on selected category
// ============================================================
function filterClassSelect() {
  const categorySelect = document.getElementById('registerCategorySelect');
  const classSelect = document.getElementById('registerClassSelect');
  if (!categorySelect || !classSelect) return;

  const catId = categorySelect.value;
  const takenForCat = (window.takenClassesByCategory && window.takenClassesByCategory[catId]) ? new Set(window.takenClassesByCategory[catId]) : new Set();

  // Get all class options from the original data
  const allClasses = Array.from(classSelect.querySelectorAll('option[data-class-id]'));

  // Clear current options except the first placeholder
  while (classSelect.options.length > 1) {
    classSelect.remove(1);
  }

  if (!catId) {
    // Add placeholder option
    const placeholder = document.createElement('option');
    placeholder.value = '';
    placeholder.textContent = 'Selecione uma modalidade primeiro...';
    classSelect.appendChild(placeholder);
    return;
  }

  // Re-add options that are not taken for this category
  allClasses.forEach(opt => {
    const classId = opt.dataset.classId;
    // NEW_SERIE_X options are never taken (they create new combined classes)
    if (classId.startsWith('NEW_SERIE_')) {
      classSelect.appendChild(opt.cloneNode(true));
    } else {
      const numericId = parseInt(classId, 10);
      if (!takenForCat.has(numericId)) {
        classSelect.appendChild(opt.cloneNode(true));
      }
    }
  });

  // If no classes available, show message
  if (classSelect.options.length <= 1) {
    const opt = document.createElement('option');
    opt.value = '';
    opt.textContent = 'Todas as turmas já estão ocupadas nesta modalidade';
    opt.disabled = true;
    classSelect.appendChild(opt);
  }
}

function filterMultiClassCheckboxes() {
  const categorySelect = document.getElementById('multiRegisterCategorySelect');
  const checkboxes = document.querySelectorAll('.multi-class-checkbox');
  if (!categorySelect) return;

  const catId = categorySelect.value;
  const takenForCat = (window.takenClassesByCategory && window.takenClassesByCategory[catId]) ? new Set(window.takenClassesByCategory[catId]) : new Set();

  checkboxes.forEach(cb => {
    const classId = parseInt(cb.dataset.classId, 10);
    const label = cb.closest('label');
    if (takenForCat.has(classId)) {
      cb.disabled = true;
      cb.checked = false;
      if (label) label.style.opacity = '0.5';
    } else {
      cb.disabled = false;
      if (label) label.style.opacity = '1';
    }
  });
  updateMultiClassCount('guestMultiClassGrid', 'guestMultiClassCount');
}

// Initialize on page load
document.addEventListener('DOMContentLoaded', () => {
  // Registration single class select
  const catSelect = document.getElementById('registerCategorySelect');
  if (catSelect) {
    catSelect.addEventListener('change', filterClassSelect);
  }

  // Registration multi-class checkboxes
  const multiCatSelect = document.getElementById('multiRegisterCategorySelect');
  if (multiCatSelect) {
    multiCatSelect.addEventListener('change', filterMultiClassCheckboxes);
  }
});