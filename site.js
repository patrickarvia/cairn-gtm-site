const sampleDeals = {
  acme: {
    name: 'Acme Corp',
    date: 'Oct 31',
    evidence: 'No buyer-confirmed close date',
    next: 'Confirm the close date with the buyer',
  },
  global: {
    name: 'Global Retail',
    date: 'Nov 15',
    evidence: 'Business case last validated 26 days ago',
    next: 'Reconfirm the economic impact with the buyer',
  },
  tech: {
    name: 'Tech Manufacturing',
    date: 'Nov 8',
    evidence: 'No material contradiction detected',
    next: 'Verify procurement is complete',
  },
  logistics: {
    name: 'Logistics Co.',
    date: 'Nov 30',
    evidence: 'Budget owner has not been identified',
    next: 'Confirm who owns the budget',
  },
};

const dealButtons = document.querySelectorAll('.deal');
document.querySelector('.deal-list').hidden = false;
const dealName = document.getElementById('deal-name');
const dealDate = document.getElementById('deal-date');
const dealProof = document.getElementById('deal-proof');
const dealNext = document.getElementById('deal-next');

dealButtons.forEach((button) => {
  button.addEventListener('click', () => {
    const deal = sampleDeals[button.dataset.deal];
    dealName.textContent = deal.name;
    dealDate.textContent = deal.date;
    dealProof.textContent = deal.evidence;
    dealNext.textContent = deal.next;

    dealButtons.forEach((option) => {
      option.setAttribute('aria-pressed', String(option === button));
    });
  });
});

// Move keyboard focus to the preview when someone opens it from the hero.
document.querySelector('.hero-actions a[href="#evidence"]').addEventListener('click', () => {
  document.getElementById('review-title').focus({ preventScroll: true });
});
