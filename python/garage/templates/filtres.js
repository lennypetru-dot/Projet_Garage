/* Filtres de la page flux : affichage seulement, aucune règle métier.
   Les statuts (data-statut) et anomalies (data-anomalie) sont écrits par Python. */
document.querySelectorAll('.filtre').forEach(function (bouton) {
  bouton.addEventListener('click', function () {
    var filtre = bouton.dataset.filtre;
    document.querySelectorAll('.filtre').forEach(function (b) {
      b.classList.toggle('actif', b === bouton);
    });
    document.querySelectorAll('.carte').forEach(function (carte) {
      var visible = filtre === 'tous' || carte.dataset.statut === filtre ||
        (filtre === 'anomalie' && carte.dataset.anomalie === '1');
      carte.style.display = visible ? '' : 'none';
    });
  });
});
