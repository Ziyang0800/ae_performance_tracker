    function openEditModal(btn) {
        const d = btn.dataset;
        document.getElementById('edit_eng_id').value = d.id;
        document.getElementById('editModalTitle').innerText = `Edit Profile: ${d.formal}`;
        document.getElementById('edit_formal_name').value = d.formal;
        document.getElementById('edit_display_name').value = d.display;
        document.getElementById('edit_display_name').placeholder = d.formal.split(' ')[0] || '';
        document.getElementById('edit_username').value = d.username;

        const stSelect = document.getElementById('edit_station_id');
        const stHelp = document.getElementById('editStationHelp');
        stSelect.value = d.stationId || '';
        if (d.stationId) {
            stSelect.disabled = true;
            stHelp.innerText = 'Station already assigned. Use the 🔁 Transfer button to move stations with history.';
        } else {
            stSelect.disabled = false;
            stHelp.innerText = 'Assign an initial station (optional for Admins).';
        }

        document.getElementById('edit_shift_hours').value = parseFloat(d.shift) === 12.0 ? '12.0' : '8.0';
        document.getElementById('edit_custom_target_pi').value = d.customPi;
        document.getElementById('edit_custom_target_pi').placeholder = `Station Default (${d.defaultPi})`;
        document.getElementById('edit_track_performance').checked = d.track === '1';
        document.getElementById('edit_joined_date').value = d.joined;
        document.getElementById('edit_activation_date').value = d.activation;
        document.getElementById('edit_resigned_date').value = d.resigned;

        bootstrap.Modal.getOrCreateInstance(document.getElementById('editStaffModal')).show();
    }
