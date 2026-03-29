document.addEventListener("DOMContentLoaded", () => {
  const programFilter = document.getElementById("programFilter");
  const statsGrid = document.getElementById("statsGrid");
  const recordsGrid = document.getElementById("recordsGrid");
  const adminCredentialsForm = document.getElementById("adminCredentialsForm");
  const adminCredentialsMessage = document.getElementById("adminCredentialsMessage");
  const saveAdminCredentialsButton = document.getElementById("saveAdminCredentialsButton");
  const openStudentModalButton = document.getElementById("openStudentModalButton");
  const openStudentListButton = document.getElementById("openStudentListButton");
  const studentModalBackdrop = document.getElementById("studentModalBackdrop");
  const closeStudentModalButton = document.getElementById("closeStudentModalButton");
  const cancelStudentModalButton = document.getElementById("cancelStudentModalButton");
  const studentAccountForm = document.getElementById("studentAccountForm");
  const studentModalMessage = document.getElementById("studentModalMessage");
  const studentAccountMessage = document.getElementById("studentAccountMessage");
  const saveStudentAccountButton = document.getElementById("saveStudentAccountButton");
  const studentListBackdrop = document.getElementById("studentListBackdrop");
  const closeStudentListButton = document.getElementById("closeStudentListButton");
  const closeStudentListFooterButton = document.getElementById("closeStudentListFooterButton");
  const studentListGrid = document.getElementById("studentListGrid");
  const studentListMessage = document.getElementById("studentListMessage");
  const studentAccountsData = document.getElementById("studentAccountsData");
  let cachedStudentAccounts = [];

  try {
    cachedStudentAccounts = JSON.parse(studentAccountsData?.textContent || "[]");
  } catch (error) {
    cachedStudentAccounts = [];
  }

  function safeAverage(values) {
    if (!values.length) {
      return "0.0";
    }

    const total = values.reduce((sum, value) => sum + value, 0);
    return (total / values.length).toFixed(1);
  }

  function renderStats(submissions) {
    const teachingRatings = submissions
      .map((item) => Number(item.teachingRating))
      .filter((value) => !Number.isNaN(value));

    const behaviourRatings = submissions
      .map((item) => Number(item.behaviourRating))
      .filter((value) => !Number.isNaN(value));

    const recommendedCount = submissions.filter((item) => item.recommendation === "Yes").length;

    const cards = [
      { label: "Total submissions", value: submissions.length },
      { label: "Avg teaching", value: safeAverage(teachingRatings) },
      { label: "Avg behaviour", value: safeAverage(behaviourRatings) },
      { label: "Recommended", value: recommendedCount }
    ];

    statsGrid.innerHTML = cards
      .map(
        (card) => `
          <article class="stat-card">
            <span>${card.label}</span>
            <strong>${card.value}</strong>
          </article>
        `
      )
      .join("");
  }

  function renderRecords(submissions) {
    if (!submissions.length) {
      recordsGrid.innerHTML = `
        <article class="record-card">
          <h3>No submissions found</h3>
          <p>Try a different program filter or wait for new feedback to arrive.</p>
        </article>
      `;
      return;
    }

    recordsGrid.innerHTML = submissions
      .map(
        (item) => `
          <article class="record-card">
            <div class="record-topline">
              <span class="record-program">${item.program || "Unknown"}</span>
              <span class="record-date">${item.receivedAt || ""}</span>
            </div>
            <h3>${item.faculty || "Faculty not set"}</h3>
            <p class="record-meta">${item.studentName || item.name || "Unknown student"} | ${item.rollNumber || "No roll number"}</p>
            <p class="record-meta">${item.studentEmail || item.email || "No email"}</p>
            <div class="rating-row">
              <span>Teaching: ${item.teachingRating || "-"}/5</span>
              <span>Behaviour: ${item.behaviourRating || "-"}/5</span>
              <span>Recommend: ${item.recommendation || "-"}</span>
            </div>
            <p>${item.comments || "No written comment provided."}</p>
          </article>
        `
      )
      .join("");
  }

  async function loadSubmissions() {
    const query = programFilter.value ? `?program=${encodeURIComponent(programFilter.value)}` : "";
    const response = await fetch(`/api/admin/submissions${query}`);
    const result = await response.json().catch(() => []);

    if (!response.ok) {
      throw new Error(result.error || "Failed to load submissions.");
    }

    renderStats(result);
    renderRecords(result);
  }

  async function saveAdminCredentials(event) {
    event.preventDefault();
    adminCredentialsMessage.textContent = "";
    adminCredentialsMessage.classList.remove("error");

    const formData = new FormData(adminCredentialsForm);
    const payload = {
      email: formData.get("email"),
      password: formData.get("password")
    };

    saveAdminCredentialsButton.disabled = true;
    saveAdminCredentialsButton.textContent = "Saving...";

    try {
      const response = await fetch("/api/admin/credentials", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(payload)
      });

      const result = await response.json().catch(() => ({}));

      if (!response.ok) {
        throw new Error(result.error || "Unable to save admin credentials.");
      }

      adminCredentialsMessage.textContent = `Admin login updated to ${result.email}.`;
    } catch (error) {
      adminCredentialsMessage.textContent = error.message;
      adminCredentialsMessage.classList.add("error");
    } finally {
      saveAdminCredentialsButton.disabled = false;
      saveAdminCredentialsButton.textContent = "Save login details";
    }
  }

  function openStudentModal() {
    studentModalBackdrop.hidden = false;
    studentModalMessage.textContent = "";
    studentModalMessage.classList.remove("error");
  }

  function closeStudentModal() {
    studentModalBackdrop.hidden = true;
    studentModalMessage.textContent = "";
    studentModalMessage.classList.remove("error");
    studentAccountForm.reset();
  }

  async function saveStudentAccount(event) {
    event.preventDefault();
    studentModalMessage.textContent = "";
    studentModalMessage.classList.remove("error");
    studentAccountMessage.textContent = "";
    studentAccountMessage.classList.remove("error");

    const formData = new FormData(studentAccountForm);
    const payload = {
      name: formData.get("name"),
      email: formData.get("email"),
      password: formData.get("password")
    };

    saveStudentAccountButton.disabled = true;
    saveStudentAccountButton.textContent = "Saving...";

    try {
      const response = await fetch("/api/admin/students", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(payload)
      });

      const result = await response.json().catch(() => ({}));

      if (!response.ok) {
        throw new Error(result.error || "Unable to add student login.");
      }

      const student = result.student || {};
      cachedStudentAccounts.push(student);
      cachedStudentAccounts.sort((left, right) => (left.email || "").localeCompare(right.email || ""));
      studentAccountMessage.textContent = `${student.name} added for ${student.program} with roll number ${student.rollNumber}.`;
      if (!studentListBackdrop.hidden) {
        renderStudentAccounts(cachedStudentAccounts);
        studentListMessage.textContent = `${cachedStudentAccounts.length} student login${cachedStudentAccounts.length === 1 ? "" : "s"} available.`;
      }
      closeStudentModal();
    } catch (error) {
      studentModalMessage.textContent = error.message;
      studentModalMessage.classList.add("error");
    } finally {
      saveStudentAccountButton.disabled = false;
      saveStudentAccountButton.textContent = "Save student login";
    }
  }

  function renderStudentAccounts(students) {
    if (!students.length) {
      studentListGrid.innerHTML = `
        <article class="record-card">
          <h3>No student logins found</h3>
          <p>Add a student login to give future access to the website.</p>
        </article>
      `;
      return;
    }

    studentListGrid.innerHTML = students
      .map(
        (student) => `
          <article class="record-card student-login-card">
            <div class="record-topline">
              <span class="record-program">${student.program || "Unknown"}</span>
              <span class="record-date">${student.rollNumber || ""}</span>
            </div>
            <h3>${student.name || "Unknown student"}</h3>
            <p class="record-meta">${student.email || "No email"}</p>
          </article>
        `
      )
      .join("");
  }

  async function loadStudentAccounts() {
    studentListMessage.textContent = "Loading student logins...";
    studentListMessage.classList.remove("error");

    const response = await fetch("/api/admin/students");
    const result = await response.json().catch(() => []);

    if (!response.ok) {
      throw new Error(result.error || "Failed to load student logins.");
    }

    cachedStudentAccounts = result;
    studentListMessage.textContent = `${cachedStudentAccounts.length} student login${cachedStudentAccounts.length === 1 ? "" : "s"} available.`;
    renderStudentAccounts(cachedStudentAccounts);
  }

  function openStudentList() {
    studentListBackdrop.hidden = false;
    renderStudentAccounts(cachedStudentAccounts);
    studentListMessage.textContent = `${cachedStudentAccounts.length} student login${cachedStudentAccounts.length === 1 ? "" : "s"} available.`;
    loadStudentAccounts().catch((error) => {
      if (!cachedStudentAccounts.length) {
        studentListMessage.textContent = error.message;
        studentListMessage.classList.add("error");
        studentListGrid.innerHTML = "";
        return;
      }

      studentListMessage.textContent = `Showing saved student logins. Live refresh failed: ${error.message}`;
      studentListMessage.classList.add("error");
    });
  }

  function closeStudentList() {
    studentListBackdrop.hidden = true;
    studentListMessage.textContent = "";
    studentListMessage.classList.remove("error");
  }

  programFilter.addEventListener("change", () => {
    loadSubmissions().catch((error) => {
      recordsGrid.innerHTML = `<article class="record-card"><p>${error.message}</p></article>`;
      statsGrid.innerHTML = "";
    });
  });

  if (adminCredentialsForm) {
    adminCredentialsForm.addEventListener("submit", saveAdminCredentials);
  }

  if (openStudentModalButton) {
    openStudentModalButton.addEventListener("click", openStudentModal);
  }

  if (openStudentListButton) {
    openStudentListButton.addEventListener("click", openStudentList);
  }

  if (closeStudentModalButton) {
    closeStudentModalButton.addEventListener("click", closeStudentModal);
  }

  if (cancelStudentModalButton) {
    cancelStudentModalButton.addEventListener("click", closeStudentModal);
  }

  if (studentModalBackdrop) {
    studentModalBackdrop.addEventListener("click", (event) => {
      if (event.target === studentModalBackdrop) {
        closeStudentModal();
      }
    });
  }

  if (closeStudentListButton) {
    closeStudentListButton.addEventListener("click", closeStudentList);
  }

  if (closeStudentListFooterButton) {
    closeStudentListFooterButton.addEventListener("click", closeStudentList);
  }

  if (studentListBackdrop) {
    studentListBackdrop.addEventListener("click", (event) => {
      if (event.target === studentListBackdrop) {
        closeStudentList();
      }
    });
  }

  if (studentAccountForm) {
    studentAccountForm.addEventListener("submit", saveStudentAccount);
  }

  loadSubmissions().catch((error) => {
    recordsGrid.innerHTML = `<article class="record-card"><p>${error.message}</p></article>`;
  });
});
