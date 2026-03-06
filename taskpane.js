Office.initialize = function () {

  // Set today's date as default
  var today = new Date();
  var dd = String(today.getDate()).padStart(2, '0');
  var mm = String(today.getMonth() + 1).padStart(2, '0');
  var yyyy = today.getFullYear();
  document.getElementById('datum').value = yyyy + '-' + mm + '-' + dd;

  document.getElementById('updateBtn').addEventListener('click', updateFields);
};

function updateFields() {
  var versie = document.getElementById('versie').value;
  var rawDate = document.getElementById('datum').value; // yyyy-mm-dd

  // Convert to dd-MM-yyyy
  var parts = rawDate.split('-');
  var datum = parts[2] + '-' + parts[1] + '-' + parts[0];

  var statusEl = document.getElementById('status');
  statusEl.className = '';
  statusEl.style.display = 'none';

  Office.context.document.customXmlParts.getByNamespaceAsync(
    'urn:pqr-template-fields',
    function (result) {
      if (!result.value || result.value.length === 0) {
        showStatus('Geen custom XML gevonden in dit document.', 'error');
        return;
      }

      result.value[0].getXmlAsync(function (xmlResult) {
        var xml = xmlResult.value;

        xml = xml.replace(/<pqr:Versie>.*?<\/pqr:Versie>/, '<pqr:Versie>' + versie + '<\/pqr:Versie>');
        xml = xml.replace(/<pqr:Datum>.*?<\/pqr:Datum>/, '<pqr:Datum>' + datum + '<\/pqr:Datum>');

        result.value[0].deleteAsync(function () {
          Office.context.document.customXmlParts.addAsync(xml, function (addResult) {
            if (addResult.status === Office.AsyncResultStatus.Succeeded) {
              showStatus('✓ Versie en datum zijn bijgewerkt!', 'success');
            } else {
              showStatus('Fout bij opslaan: ' + addResult.error.message, 'error');
            }
          });
        });
      });
    }
  );
}

function showStatus(message, type) {
  var statusEl = document.getElementById('status');
  statusEl.textContent = message;
  statusEl.className = type;
}
