<script>
document.addEventListener('DOMContentLoaded', function () {

    // 1. Notification Click Handler (Prevents 404 on dummy links)
    const notificationList = document.querySelector('.notification-list');
    if (notificationList) {
        notificationList.addEventListener('click', function (e) {
            const item = e.target.closest('.notif-item');
            if (!item) return;

            const targetUrl = item.getAttribute('href');

            // Prevent 404 error if link is empty, '#' or JavaScript placeholder
            if (!targetUrl || targetUrl === '#' || targetUrl === 'javascript:void(0);') {
                e.preventDefault();
            }
        });
    }

    // 2. Task Row Selection Handler
    document.querySelectorAll(".task-row").forEach(function (row) {
        row.addEventListener("click", function () {
            // Remove highlight from all rows
            document.querySelectorAll(".task-row").forEach(function (r) {
                r.classList.remove("table-primary");
            });

            // Highlight selected row
            this.classList.add("table-primary");

            // Set hidden delete input value safely
            const deleteInput = document.getElementById("delete_id");
            if (deleteInput && this.dataset.id) {
                deleteInput.value = this.dataset.id;
            }
        });
    });

});
</script>