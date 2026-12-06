/**
 * Клиентская логика формы формирования ведомости.
 *
 * Скрипт загружает справочники с FastAPI, управляет зависимыми списками,
 * собирает выбранные позиции разделов II и III и скачивает сформированный XLSX.
 */

// Элементы управления шапкой ведомости.
const workTypeSelect = document.getElementById("workType");
const stationSelect = document.getElementById("station");
const equipmentSelect = document.getElementById("equipment");

// Множественный список дополнительных работ из файла «Раздел-2.xlsx».
const section2Select = document.getElementById("section2Items");
// Список специальных ремонтных работ, загружаемый с листа «ГТК» раздела III.
const section3Select = document.getElementById("section3Items");
const generateButton = document.getElementById("generateButton");
const statusBox = document.getElementById("status");

/** Отображает пользователю информационное, успешное или ошибочное сообщение. */
function setStatus(message, type = "") {
  statusBox.textContent = message;
  statusBox.className = `status ${type}`.trim();
}

/** Заполняет обычный HTML select значениями и первым поясняющим пунктом. */
function fillSelect(select, options, placeholder) {
  select.innerHTML = "";

  const emptyOption = document.createElement("option");
  emptyOption.value = "";
  emptyOption.textContent = placeholder;
  select.appendChild(emptyOption);

  for (const optionValue of options) {
    const option = document.createElement("option");
    option.value = optionValue;
    option.textContent = optionValue;
    select.appendChild(option);
  }
}

/**
 * Пересчитывает доступность кнопки формирования.
 * Выбор разделов II и III необязателен: пустые списки оставляют эти разделы пустыми.
 */
function updateGenerateState() {
  generateButton.disabled = !(
    workTypeSelect.value && stationSelect.value && equipmentSelect.value
  );
}

/** Загружает список компрессорных станций из серверного справочника. */
async function loadStations() {
  try {
    const response = await fetch("/api/stations");
    if (!response.ok) {
      const errorData = await response.json();
      throw new Error(errorData.detail || "Не удалось загрузить список КС.");
    }

    const data = await response.json();
    fillSelect(stationSelect, data.stations, "Выберите КС");
    stationSelect.disabled = false;
  } catch (error) {
    fillSelect(stationSelect, [], "Ошибка загрузки КС");
    setStatus(error.message, "error");
  }
}

/** Загружает только те ГПА, которые относятся к выбранной КС. */
async function loadEquipment(station) {
  equipmentSelect.disabled = true;
  fillSelect(equipmentSelect, [], "Загрузка списка ГПА…");

  try {
    const response = await fetch(`/api/equipment?station=${encodeURIComponent(station)}`);
    if (!response.ok) {
      const errorData = await response.json();
      throw new Error(errorData.detail || "Не удалось загрузить список ГПА.");
    }

    const data = await response.json();
    fillSelect(equipmentSelect, data.equipment, "Выберите ГПА");
    equipmentSelect.disabled = false;
  } catch (error) {
    fillSelect(equipmentSelect, [], "Ошибка загрузки ГПА");
    setStatus(error.message, "error");
  }
}

/** Загружает каталог дополнительных работ для множественного выбора. */
async function loadSection2Items() {
  section2Select.disabled = true;

  try {
    const response = await fetch("/api/section-2/items");
    if (!response.ok) {
      const errorData = await response.json();
      throw new Error(errorData.detail || "Не удалось загрузить список раздела II.");
    }

    const data = await response.json();
    section2Select.innerHTML = "";

    // Каждая option хранит идентификатор позиции (A + B), а пользователю
    // показывается читабельная подпись «номер — наименование».
    for (const item of data.items) {
      const option = document.createElement("option");
      option.value = item.id;
      option.textContent = item.label;
      section2Select.appendChild(option);
    }

    section2Select.disabled = false;
  } catch (error) {
    section2Select.innerHTML = "";
    section2Select.disabled = true;
    setStatus(error.message, "error");
  }
}

/** Возвращает идентификаторы всех выбранных пользователем позиций раздела II. */
function getSelectedSection2Items() {
  return Array.from(section2Select.selectedOptions, (option) => option.value);
}

/** Загружает каталог специальных ремонтных работ с листа «ГТК» раздела III. */
async function loadSection3Items() {
  section3Select.disabled = true;

  try {
    const response = await fetch("/api/section-3/items");
    if (!response.ok) {
      const errorData = await response.json();
      throw new Error(errorData.detail || "Не удалось загрузить список раздела III.");
    }

    const data = await response.json();
    section3Select.innerHTML = "";

    // Значение option — составной идентификатор A+B, подпись — номер и наименование.
    for (const item of data.items) {
      const option = document.createElement("option");
      option.value = item.id;
      option.textContent = item.label;
      section3Select.appendChild(option);
    }

    section3Select.disabled = false;
  } catch (error) {
    section3Select.innerHTML = "";
    section3Select.disabled = true;
    setStatus(error.message, "error");
  }
}

/** Возвращает идентификаторы выбранных пользователем позиций раздела III. */
function getSelectedSection3Items() {
  return Array.from(section3Select.selectedOptions, (option) => option.value);
}

// При смене КС ранее выбранный агрегат обязательно сбрасывается: он может
// не относиться к новой станции. Затем загружается новый список ГПА.
stationSelect.addEventListener("change", async () => {
  equipmentSelect.value = "";
  updateGenerateState();

  if (stationSelect.value) {
    await loadEquipment(stationSelect.value);
  } else {
    equipmentSelect.disabled = true;
    fillSelect(equipmentSelect, [], "Сначала выберите КС");
  }
});

// Для формирования шапки достаточно выбрать вид работ, КС и ГПА.
workTypeSelect.addEventListener("change", updateGenerateState);
equipmentSelect.addEventListener("change", updateGenerateState);

/** Отправляет параметры формы на сервер и сохраняет полученный XLSX. */
generateButton.addEventListener("click", async () => {
  if (!workTypeSelect.value || !stationSelect.value || !equipmentSelect.value) {
    return;
  }

  generateButton.disabled = true;
  generateButton.textContent = "Формирование…";
  setStatus("Формируем файл, пожалуйста, подождите.");

  try {
    const response = await fetch("/api/generate", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        work_type: workTypeSelect.value,
        station: stationSelect.value,
        equipment: equipmentSelect.value,
        section_2_item_ids: getSelectedSection2Items(),
        section_3_item_ids: getSelectedSection3Items(),
      }),
    });

    if (!response.ok) {
      let detail = "Не удалось сформировать ведомость.";
      try {
        detail = (await response.json()).detail || detail;
      } catch (_) {
        // Если сервер вернул не JSON, оставляем стандартное сообщение.
      }
      throw new Error(detail);
    }

    // Получаем имя файла из Content-Disposition, чтобы сохранить его с именем,
    // сформированным сервером (станция, ГПА, вид работ и временная метка).
    const blob = await response.blob();
    const disposition = response.headers.get("Content-Disposition") || "";
    const filenameMatch = disposition.match(/filename\*=UTF-8''([^;]+)|filename="?([^";]+)"?/i);
    const filename = filenameMatch
      ? decodeURIComponent(filenameMatch[1] || filenameMatch[2])
      : "Ведомость_ГПА.xlsx";

    const downloadUrl = URL.createObjectURL(blob);
    const anchor = document.createElement("a");
    anchor.href = downloadUrl;
    anchor.download = filename;
    document.body.appendChild(anchor);
    anchor.click();
    anchor.remove();
    URL.revokeObjectURL(downloadUrl);

    setStatus("Файл сформирован и скачан.", "success");
  } catch (error) {
    setStatus(error.message, "error");
  } finally {
    generateButton.textContent = "Сформировать ведомость";
    updateGenerateState();
  }
});

// Загружаем независимые справочники при открытии страницы.
loadStations();
loadSection2Items();
loadSection3Items();
