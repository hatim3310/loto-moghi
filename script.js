/* =============================================
   LOTO MOGHI — Dashboard Logic
   Fetch JSON · Search · GSAP Animations
   ============================================= */

document.addEventListener('DOMContentLoaded', () => {

    let DATA = null;

    // ── Fetch Data ─────────────────────────────────
    fetch('loto_data.json')
        .then(r => {
            if (!r.ok) throw new Error(r.status);
            return r.json();
        })
        .then(data => {
            DATA = data;
            render(data);
            initAnimations();
        })
        .catch(err => {
            console.error('Erreur de chargement:', err);
            document.getElementById('tableBadge').textContent = 'Erreur de chargement';
        });

    // ── Render UI ──────────────────────────────────
    function render(data) {
        const hist = data.historique;

        // Badges
        document.getElementById('badgeTotal').textContent = hist.length + ' tirages';
        if (hist.length > 0) {
            const first = hist[0].Date.split('/')[2];
            const last  = hist[hist.length - 1].Date.split('/')[2];
            document.getElementById('badgePeriode').textContent = first + ' – ' + last;
        }

        // Hot Numbers
        const hotEl = document.getElementById('hotList');
        hotEl.innerHTML = data.chauds.map(n =>
            '<span class="num-badge">' + n + '</span>'
        ).join('');

        // Cold Numbers
        const coldEl = document.getElementById('coldList');
        coldEl.innerHTML = data.froids.map(n =>
            '<span class="num-badge">' + n + '</span>'
        ).join('');

        // History Table
        const tbody = document.getElementById('tableBody');
        let html = '';
        for (let i = 0; i < hist.length; i++) {
            const r = hist[i];
            html += '<tr>'
                + '<td>' + r.Date + '</td>'
                + '<td>' + r.N1 + '</td>'
                + '<td>' + r.N2 + '</td>'
                + '<td>' + r.N3 + '</td>'
                + '<td>' + r.N4 + '</td>'
                + '<td>' + r.N5 + '</td>'
                + '<td>' + r.N6 + '</td>'
                + '<td class="td--comp">' + (r.Complementaire != null ? r.Complementaire : '-') + '</td>'
                + '<td class="td--joker">' + (r.Joker || '-') + '</td>'
                + '<td>' + r.Pairs + '</td>'
                + '<td>' + r.Impairs + '</td>'
                + '</tr>';
        }
        tbody.innerHTML = html;
        document.getElementById('tableBadge').textContent = hist.length + ' tirages';

        // Pre-fill search with latest draw
        if (hist.length > 0) {
            const latest = hist[hist.length - 1];
            document.getElementById('dateInput').value = latest.Date;
            showResult(latest);
        }
    }

    // ── Search ─────────────────────────────────────
    const input = document.getElementById('dateInput');
    input.addEventListener('input', function() {
        if (!DATA) return;
        const val = this.value.trim();
        const found = DATA.historique.find(r => r.Date === val);
        if (found) {
            showResult(found);
        } else {
            document.getElementById('resultPanel').classList.add('hidden');
        }
    });

    function showResult(row) {
        const panel = document.getElementById('resultPanel');
        panel.classList.remove('hidden');

        document.getElementById('resDate').textContent = row.Date;
        document.getElementById('ball1').textContent    = row.N1;
        document.getElementById('ball2').textContent    = row.N2;
        document.getElementById('ball3').textContent    = row.N3;
        document.getElementById('ball4').textContent    = row.N4;
        document.getElementById('ball5').textContent    = row.N5;
        document.getElementById('ball6').textContent    = row.N6;
        document.getElementById('ballComp').textContent = row.Complementaire != null ? row.Complementaire : '-';
        document.getElementById('resJoker').textContent = row.Joker || '-';
        document.getElementById('resPairs').textContent = row.Pairs;
        document.getElementById('resImpairs').textContent = row.Impairs;

        // Animate balls
        if (typeof gsap !== 'undefined') {
            gsap.fromTo('.ball',
                { scale: 0, opacity: 0 },
                { scale: 1, opacity: 1, duration: 0.45, stagger: 0.06, ease: 'back.out(1.7)' }
            );
        }
    }

    // ── GSAP Animations ────────────────────────────
    function initAnimations() {
        if (typeof gsap === 'undefined') return;

        gsap.from('.header', {
            y: -40, opacity: 0, duration: 0.8, ease: 'power3.out'
        });

        gsap.from('.panel--search', {
            y: 30, opacity: 0, duration: 0.7, ease: 'power3.out', delay: 0.15
        });

        gsap.from('.card', {
            y: 40, opacity: 0, duration: 0.7, stagger: 0.15, ease: 'power3.out', delay: 0.3
        });

        gsap.from('.num-badge', {
            scale: 0, opacity: 0, duration: 0.4, stagger: 0.06, ease: 'back.out(2)', delay: 0.6
        });

        gsap.from('.panel--table', {
            y: 40, opacity: 0, duration: 0.8, ease: 'power3.out', delay: 0.5
        });
    }
});
