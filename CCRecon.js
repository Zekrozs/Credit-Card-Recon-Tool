"use strict";

const DOM = {
  pastTransactionsBtn: document.getElementById("previousDataFile"),
  ReconDateDialog: document.getElementById("select-recon-date"),
  dateListContainer: document.getElementById("list-container"),
};

const CARD_SCHEMES = {
  VISA: "visa",
  MASTER: "master",
  MADA: "mada",
};
let appState = {
  workBook: null,
  reconcilliationData: null,
  results: [],
  sessionType: CARD_SCHEMES.VISA,
  resultsWorkBook: null,
};
function includesText(value, text) {
  return (value ?? "").toUpperCase().includes(text.toUpperCase());
}
const EXCEL_EPOCH_OFFSET = 25569;
const MILLISECONDS_PER_DAY = 24 * 60 * 60 * 1000;
function excelSerialToDate(serialDate) {
  const serial = +serialDate;

  if (!Number.isFinite(serial)) {
    return null;
  }

  return new Date((serial - EXCEL_EPOCH_OFFSET) * MILLISECONDS_PER_DAY);
}

function toDateKey(value) {
  if (value === null || value === undefined) {
    return null;
  }

  const date = value instanceof Date ? value : new Date(value);

  return [
    date.getFullYear(),
    String(date.getMonth() + 1).padStart(2, "0"),
    String(date.getDate()).padStart(2, "0"),
  ].join("-");
}

// Excel stores a time as a fraction of a day: 0.5 is 12:00
function excelTimeToText(value) {
  const fraction = Number(value);

  if (!Number.isFinite(fraction)) {
    return value;
  }

  const totalSeconds = Math.round(fraction * 24 * 60 * 60);
  const hours = Math.floor(totalSeconds / 3600);
  const minutes = Math.floor((totalSeconds % 3600) / 60);

  return `${String(hours).padStart(2, "0")}:${String(minutes).padStart(2, "0")}`;
}

// BUSINESS_TIME is not listed because it is already stored as "HH:MM" text
const DETAIL_FORMATTERS = {
  "Transaction Date DD:MM:YYYY": (value) => toDateKey(excelSerialToDate(value)),
  "Posting Date DD:MM:YYYY": (value) => toDateKey(excelSerialToDate(value)),
  "Transaction Time": excelTimeToText,
  BUSINESS_DATE: toDateKey,
};

// Payment columns shown first in the details dialog, in this order
const PAYMENT_DETAIL_ORDER = [
  "Terminal ID",
  "Merchant ID",
  "Account Number",
  "Card Type",
  "Transaction Date DD:MM:YYYY",
  "Transaction Time",
  "Card Number",
  "Transaction Amount",
  "Posting Date DD:MM:YYYY",
  "RRN",
  "Authorization Code",
];

function getOrderedDetailKeys(transaction) {
  const allKeys = Object.keys(transaction);
  const firstKeys = PAYMENT_DETAIL_ORDER.filter((key) => allKeys.includes(key));
  const remainingKeys = allKeys.filter((key) => !firstKeys.includes(key));

  return [...firstKeys, ...remainingKeys];
}

function compareMatchingAmounts(a, b) {
  return a.payment["Transaction Amount"] - b.payment["Transaction Amount"];
}

function comparePendingJournal(a, b) {
  const dateOne = toDateKey(a.BUSINESS_DATE);
  const dateTwo = toDateKey(b.BUSINESS_DATE);
  return new Date(dateOne).getTime() - new Date(dateTwo).getTime();
}

function comparePendingPayments(a, b) {
  const dateOne = toDateKey(
    excelSerialToDate(a["Transaction Date DD:MM:YYYY"]),
  );
  const dateTwo = toDateKey(
    excelSerialToDate(b["Transaction Date DD:MM:YYYY"]),
  );
  return new Date(dateOne).getTime() - new Date(dateTwo).getTime();
}

function basicCompare(a, b) {
  return a - b;
}

function sortMatching(matched) {
  return matched.sort(compareMatchingAmounts);
}

function sortPendingJournal(unmatchingJournal) {
  return unmatchingJournal.sort(comparePendingJournal);
}
function sortPendingPayments(unmatchingPayments) {
  return unmatchingPayments.sort(comparePendingPayments);
}

function removeCorrections(postings) {
  const correctionIndex = new Set();
  postings.forEach((posting, index) => {
    if (correctionIndex.has(index)) return;
    for (let nextIndex = index + 1; nextIndex < postings.length; nextIndex++) {
      if (includesText(posting["REFERENCE"], "REFUND")) break;
      if (correctionIndex.has(nextIndex)) continue;
      const valueOne = posting[["PRINT_CASHIER_CREDIT"]];
      const valueTwo = postings[nextIndex][["PRINT_CASHIER_CREDIT"]];

      if (+valueOne + +valueTwo === 0) {
        correctionIndex.add(index);
        correctionIndex.add(nextIndex);
        break;
      }
    }
  });
  return postings.filter((_, index) => !correctionIndex.has(index));
}

function validateDeletionReason(reason) {
  const deletionReasonRegex = /^(?=.{5,50}$)\S(?:.*\S)?\s*$/;

  if (typeof reason !== "string" || !deletionReasonRegex.test(reason)) {
    throw new Error(
      "Deletion reason must be between 5 and 50 characters, cannot start with spaces, and cannot contain only spaces",
    );
  }

  return reason;
}

function getDeletionReason() {
  const reason = prompt("Please specify the deletion reason.");

  if (reason === null) {
    throw new Error("deletion operation cancelled");
  }

  return validateDeletionReason(reason);
}

function validateRestorationReason(reason) {
  const restorationReasonRegex = /^(?=.{5,50}$)\S(?:.*\S)?\s*$/;

  if (typeof reason !== "string" || !restorationReasonRegex.test(reason)) {
    throw new Error(
      "Restoration reason must be between 5 and 50 characters, cannot start with spaces, and cannot contain only spaces",
    );
  }

  return reason;
}
function getRestoredReason() {
  const reason = prompt("Please specify the restoration reason.");

  if (reason === null) {
    throw new Error("restoration operation cancelled");
  }

  return validateRestorationReason(reason);
}

function ensurePendingTransactionId(transaction, usedIds = new Set()) {
  if (!transaction || typeof transaction !== "object") return transaction;

  if (
    typeof transaction.Pending_ID !== "string" ||
    !transaction.Pending_ID ||
    usedIds.has(transaction.Pending_ID)
  ) {
    let pendingId;
    do {
      pendingId = crypto.randomUUID();
    } while (usedIds.has(pendingId));

    transaction.Pending_ID = pendingId;
  }

  usedIds.add(transaction.Pending_ID);
  return transaction;
}

function ensurePendingTransactionIds(transactions, usedIds = new Set()) {
  if (!Array.isArray(transactions)) return;

  transactions.forEach((transaction) => {
    ensurePendingTransactionId(transaction, usedIds);
  });
}

function ensureMissingPendingTransactionId(transaction, usedIds = new Set()) {
  if (!transaction || typeof transaction !== "object") return transaction;

  if (typeof transaction.Pending_ID !== "string" || !transaction.Pending_ID) {
    ensurePendingTransactionId(transaction, usedIds);
  } else {
    usedIds.add(transaction.Pending_ID);
  }

  return transaction;
}

function archiveDeletedData(transactionType, typeData, reason) {
  const deletionDate = new Date().toLocaleDateString();
  const deletionData = {};
  deletionData.Deleted_on = deletionDate;
  deletionData.Deletion_reason = reason;
  deletionData["Transaction"] = typeData;
  deletionData.Transaction_type = transactionType;
  deletionData.Deletion_ID = crypto.randomUUID();
  return deletionData;
}

function matchTransactions(postings, payments) {
  let usedJournalTransactions = new Set();
  const matchingTransactions = [];
  const unmatchingPayments = [];
  payments.forEach((payment) => {
    const revenueIndex = postings.findIndex(
      (revenue, index) =>
        !usedJournalTransactions.has(index) &&
        +revenue["PRINT_CASHIER_CREDIT"] === +payment["Transaction Amount"],
    );

    if (revenueIndex === -1) {
      unmatchingPayments.push(payment);
    } else {
      usedJournalTransactions.add(revenueIndex);
      matchingTransactions.push({
        payment,
        revenue: postings[revenueIndex],
      });
    }
  });
  const unmatchingJournal = postings.filter(
    (_, index) => !usedJournalTransactions.has(index),
  );

  return {
    matchingTransactions,
    unmatchingPayments,
    unmatchingJournal,
  };
}

class pendingTransactionsStore {
  #fileHandle;
  #dataStore;
  #setLimit() {
    const maxDeletedLimit = 200;
    for (let key in this.#dataStore.deletedTransactions) {
      const group = this.#dataStore.deletedTransactions[key];
      if (!Array.isArray(group)) continue;
      if (group.length > maxDeletedLimit)
        group.splice(0, group.length - maxDeletedLimit);
    }
  }
  #findPendingIndex(id, transactions, itemType) {
    const index = transactions.findIndex(
      (transaction) => transaction.Pending_ID === id,
    );

    if (index === -1) {
      throw new Error(`Pending ${itemType} with ID ${id} not found`);
    }

    return index;
  }
  #extractPendingTransaction(index, transactions) {
    const [transaction] = transactions.splice(index, 1);
    ensurePendingTransactionId(
      transaction,
      new Set(
        transactions
          .map((pendingTransaction) => pendingTransaction.Pending_ID)
          .filter(Boolean),
      ),
    );
    return transaction;
  }
  #archiveDeletedTransaction(transactionType, transaction, reason) {
    const deletedTransactionInfo = archiveDeletedData(
      transactionType,
      transaction,
      reason,
    );
    this.#dataStore.deletedTransactions[`${transactionType}s`].push(
      deletedTransactionInfo,
    );
    this.#setLimit();
  }
  #findDeletedIndex(id, deletedGroup, group) {
    const transactionIndex = deletedGroup.findIndex(
      (transaction) => transaction.Deletion_ID === id,
    );

    if (transactionIndex === -1) {
      throw new Error(`Transaction with ID ${id} not found in ${group}`);
    }

    return transactionIndex;
  }
  #validateRestorationType(restoredTransaction, id, group) {
    const expectedType = group === "payments" ? "payment" : "posting";

    if (restoredTransaction.Transaction_type !== expectedType) {
      throw new Error(
        `Transaction type mismatch for ID ${id} in group ${group}`,
      );
    }
  }
  #addRestoredTransactionToPending(restoredTransaction, group) {
    ensureMissingPendingTransactionId(
      restoredTransaction.Transaction,
      new Set(
        [
          ...this.#dataStore.pendingTransactions.previousPayments,
          ...this.#dataStore.pendingTransactions.previousPostings,
        ]
          .map((transaction) => transaction.Pending_ID)
          .filter(Boolean),
      ),
    );

    if (group === "payments") {
      this.#dataStore.pendingTransactions.previousPayments.push(
        restoredTransaction.Transaction,
      );
    } else {
      this.#dataStore.pendingTransactions.previousPostings.push(
        restoredTransaction.Transaction,
      );
    }
  }

  constructor(fileHandle, data) {
    this.#fileHandle = fileHandle;
    this.#dataStore = data;
  }
  static async load(fileHandle) {
    if (!fileHandle) {
      throw new Error("please Select a JSON file");
    }

    try {
      const file = await fileHandle.getFile();
      const text = await file.text();
      const data = await JSON.parse(text);

      if (
        !data.pendingTransactions ||
        typeof data.pendingTransactions !== "object"
      ) {
        throw new Error("missing pendingTransactions object");
      }
      if (
        !data.deletedTransactions ||
        typeof data.deletedTransactions !== "object"
      ) {
        throw new Error("missing deletedTransactions object");
      }

      if (!Array.isArray(data.pendingTransactions.previousPayments)) {
        data.pendingTransactions.previousPayments = [];
      }
      if (!Array.isArray(data.pendingTransactions.previousPostings)) {
        data.pendingTransactions.previousPostings = [];
      }
      if (!Array.isArray(data.deletedTransactions.payments)) {
        data.deletedTransactions.payments = [];
      }
      if (!Array.isArray(data.deletedTransactions.postings)) {
        data.deletedTransactions.postings = [];
      }

      if (!Array.isArray(data.restoredTransactions)) {
        data.restoredTransactions = [];
      }

      const usedPendingIds = new Set();
      ensurePendingTransactionIds(
        data.pendingTransactions.previousPayments,
        usedPendingIds,
      );
      ensurePendingTransactionIds(
        data.pendingTransactions.previousPostings,
        usedPendingIds,
      );

      for (const group of ["payments", "postings"]) {
        data.deletedTransactions[group].forEach((deletedTransaction) => {
          ensureMissingPendingTransactionId(
            deletedTransaction?.Transaction,
            usedPendingIds,
          );
        });
      }

      data.restoredTransactions.forEach((restoredTransaction) => {
        ensureMissingPendingTransactionId(
          restoredTransaction?.Transaction,
          usedPendingIds,
        );
      });

      console.log(`${file.name} loaded`);

      return new pendingTransactionsStore(fileHandle, data);
    } catch (error) {
      throw new Error(`couldn't load pending transactions: ${error.message}`);
    }
  }

  getPayments() {
    return structuredClone(
      this.#dataStore.pendingTransactions.previousPayments,
    );
  }

  getPostings() {
    return structuredClone(
      this.#dataStore.pendingTransactions.previousPostings,
    );
  }

  getTransactionByPendingId(id, group) {
    let data;

    if (group === "pendingPayments") {
      data = this.#dataStore.pendingTransactions.previousPayments;
    } else {
      data = this.#dataStore.pendingTransactions.previousPostings;
    }
    const index = this.#findPendingIndex(id, data, group);

    return structuredClone(data[index]);
  }

  update(result) {
    this.#dataStore.pendingTransactions.previousPayments = [
      ...result.unmatchingPayments,
    ];
    this.#dataStore.pendingTransactions.previousPostings = [
      ...result.unmatchingJournal,
    ];

    const usedPendingIds = new Set();
    ensurePendingTransactionIds(
      this.#dataStore.pendingTransactions.previousPayments,
      usedPendingIds,
    );
    ensurePendingTransactionIds(
      this.#dataStore.pendingTransactions.previousPostings,
      usedPendingIds,
    );
  }

  removePayment(id) {
    const payments = this.#dataStore.pendingTransactions.previousPayments;
    const index = this.#findPendingIndex(id, payments, "payment");
    const deletionReason = getDeletionReason();
    const payment = this.#extractPendingTransaction(index, payments);
    this.#archiveDeletedTransaction("payment", payment, deletionReason);
    console.log("payment deleted. It will reflect in the next day");

    return payment;
  }

  removePosting(id) {
    const postings = this.#dataStore.pendingTransactions.previousPostings;
    const index = this.#findPendingIndex(id, postings, "posting");
    const deletionReason = getDeletionReason();
    const posting = this.#extractPendingTransaction(index, postings);
    this.#archiveDeletedTransaction("posting", posting, deletionReason);
    console.log("Posting deleted. It will reflect in the next day");
    return posting;
  }

  restoreDeletedTransaction(id, group) {
    if (group !== "payments" && group !== "postings") {
      throw new Error(
        `Invalid group: ${group}. Must be 'payments' or 'postings'.`,
      );
    }

    const deletedGroup = this.#dataStore.deletedTransactions[group];
    if (!Array.isArray(deletedGroup)) {
      throw new Error(
        `Deleted transaction group ${group} is missing or invalid`,
      );
    }

    const transactionIndex = this.#findDeletedIndex(id, deletedGroup, group);
    const transactionToRestore = deletedGroup[transactionIndex];
    this.#validateRestorationType(transactionToRestore, id, group);
    const restorationReason = getRestoredReason();
    const [restoredTransaction] = deletedGroup.splice(transactionIndex, 1);
    restoredTransaction.Restoration_reason = restorationReason;
    restoredTransaction.Restored_on = new Date().toLocaleDateString();

    if (!Array.isArray(this.#dataStore.restoredTransactions)) {
      this.#dataStore.restoredTransactions = [];
    }
    try {
      this.#dataStore.restoredTransactions.push(restoredTransaction);

      this.#addRestoredTransactionToPending(restoredTransaction, group);
    } catch (error) {
      const restoredIndex =
        this.#dataStore.restoredTransactions.indexOf(restoredTransaction);

      if (restoredIndex !== -1) {
        this.#dataStore.restoredTransactions.splice(restoredIndex, 1);
      }
      delete restoredTransaction.Restoration_reason;
      delete restoredTransaction.Restored_on;
      deletedGroup.splice(transactionIndex, 0, restoredTransaction);

      throw error;
    }

    console.log(`Transaction with ID ${id} restored from ${group}`);
    return restoredTransaction;
  }

  async save() {
    const permission = await this.#fileHandle.requestPermission({
      mode: "readwrite",
    });
    if (permission !== "granted") {
      throw new Error("write permission was denied");
    }

    const writable = await this.#fileHandle.createWritable();

    try {
      await writable.write(JSON.stringify(this.#dataStore, null, 2));
    } finally {
      await writable.close();
    }
    console.log(`${this.#fileHandle.name} updated`);
  }

  async backUp() {
    const timestamp = new Date().toISOString().replace(/[:.]/g, "-");

    const backUpHandle = await window.showSaveFilePicker({
      suggestedName: `pending-transactions-backup-${timestamp}.json`,
      types: [
        {
          description: "JSON file",
          accept: {
            "application/json": [".json"],
          },
        },
      ],
    });

    const writable = await backUpHandle.createWritable();

    try {
      await writable.write(JSON.stringify(this.#dataStore, null, 2));
      console.log(`${backUpHandle.name} backed up`);
      return true;
    } finally {
      await writable.close();
    }
  }
}
class Workbook {
  #data;
  #sheet;
  constructor(data) {
    this.#data = data;
  }
  // file is added by user
  static async create(file) {
    let response;
    try {
      response = await fetch(file);
    } catch (e) {
      throw new Error(`network error: ${e.message}`);
    }

    if (response.status != 200) {
      throw new Error(`something went wrong. status: ${response.status}`);
    }

    let AB;
    try {
      AB = await response.arrayBuffer();
    } catch (e) {
      throw new Error(`Memory error: ${e.message}`);
    }

    const data = await XLSX.read(AB);
    if (!data) {
      throw new Error("could not read workbook data");
    }

    return new Workbook(data);
  }
  getReconSheet() {
    if (!this.#data || !this.#data.SheetNames?.length) {
      throw new Error(`Workbook data is unavailable`);
    }
    const firstSheetName = this.#data.SheetNames[0];
    const worksheet = this.#data.Sheets[firstSheetName];
    this.#sheet = XLSX.utils.sheet_to_json(worksheet);
    console.log(this.#sheet);
  }
  getRows() {
    if (!this.#sheet) {
      throw new Error("The reconciliation sheet has not been loaded");
    }
    return structuredClone(this.#sheet);
  }
  // paymentdate is added by user
  static getTransactions(
    journalInstance,
    merchantInstance,
    paymentDate,
    cardScheme,
  ) {
    const journalRows = journalInstance.getRows();
    const merchantRows = merchantInstance.getRows();
    if (!journalRows || !merchantRows) {
      throw new Error(`one or more recon sheet is unavaliable`);
    }
    const PaymentsForDate = merchantInstance.#sheet.filter(
      (requestedDay) => requestedDay["Posting Date DD:MM:YYYY"] == paymentDate,
    );
    if (PaymentsForDate.length === 0) {
      throw new Error(`could not get date: ${paymentDate}`);
    }
    const schemePaymentsForDate = PaymentsForDate.filter((card) =>
      includesText(card["Card Type"], cardScheme),
    ); // added by user
    const ECOMPaymentsForScheme = PaymentsForDate.filter((transaction) =>
      includesText(transaction["Channel"], "ECOM"),
    ).filter((card) => includesText(card["Card Type"], cardScheme)); //added by user

    const reconPosPayments = schemePaymentsForDate.filter(
      (transaction) =>
        includesText(transaction["Channel"], "POS") ||
        (includesText(transaction["Channel"], "ECOM") &&
          includesText(transaction["Transaction Type"], "CREDIT")),
    );

    const parsedMerchantDate = excelSerialToDate(+paymentDate);
    if (!parsedMerchantDate) return;
    const manualSettelmentWindow = 3;
    const MicrosSettelmentWindow = 1;
    const foSerialDate = new Date(
      parsedMerchantDate.getTime() -
        manualSettelmentWindow * MILLISECONDS_PER_DAY,
    );
    const microsSerialDate = new Date(
      parsedMerchantDate.getTime() -
        MicrosSettelmentWindow * MILLISECONDS_PER_DAY,
    );
    const manualPostingsForDate = journalInstance.#sheet
      .filter(
        (manualPosting) =>
          toDateKey(manualPosting["BUSINESS_DATE"]) === toDateKey(foSerialDate),
      )
      .filter((transaction) => includesText(transaction["TRX_DESC"], "MANUAL"))
      .filter(
        (type) =>
          !(
            includesText(type["REMARK"], "LINK") ||
            includesText(type["CREDIT_CARD_SUPPLEMENT"], "LINK") ||
            includesText(type["REFERENCE"], "LINK")
          ),
      );

    const microsPostingsForDate = journalInstance.#sheet
      .filter(
        (POSPosting) =>
          toDateKey(POSPosting["BUSINESS_DATE"]) == toDateKey(microsSerialDate),
      )
      .filter((transaction) => includesText(transaction["TRX_DESC"], "POS"));

    return {
      manualPostingsForDate,
      microsPostingsForDate,
      reconPosPayments,
      paymentDate,
    };
  }
}

class ReconciliationSession {
  #journal;
  #merchant;
  #store;
  #cardScheme;

  constructor(journal, merchant, store, cardScheme) {
    this.#journal = journal;
    this.#merchant = merchant;
    this.#store = store;
    this.#cardScheme = cardScheme;
  }

  static async open(journal, merchant, fileHandle, cardScheme) {
    const store = await pendingTransactionsStore.load(fileHandle);

    return new ReconciliationSession(journal, merchant, store, cardScheme);
  }

  reconcile(paymentDate) {
    const reconData = Workbook.getTransactions(
      this.#journal,
      this.#merchant,
      paymentDate,
      this.#cardScheme,
    );

    if (!reconData) {
      throw new Error("Could not get reconciliation data");
    }

    const allPayments = [
      ...this.#store.getPayments(),
      ...reconData.reconPosPayments,
    ];

    const currentPostings = [
      ...reconData.manualPostingsForDate,
      ...reconData.microsPostingsForDate,
    ];

    const reconJournal = [
      ...removeCorrections(currentPostings),
      ...this.#store.getPostings(),
    ];

    const result = matchTransactions(reconJournal, allPayments);

    this.#store.update(result);
    return result;
  }

  getTransactionByPendingId(id, group) {
   return this.#store.getTransactionByPendingId(id, group);
  }

  removePosting(id) {
    return this.#store.removePosting(id);
  }

  removePayment(id) {
    return this.#store.removePayment(id);
  }
  restoreDeletedTransaction(id, group) {
    return this.#store.restoreDeletedTransaction(id, group);
  }
  save() {
    return this.#store.save();
  }

  backUp() {
    return this.#store.backUp();
  }
  getSessionType() {
    return this.#cardScheme;
  }

  getPayments() {
    return this.#store.getPayments();
  }

  getPostings() {
    return this.#store.getPostings();
  }
}

class ExcelExporter {
  #fileHandle;
  #resultWorkbook;
  #cardScheme;

  constructor(fileHandle, resultWorkbook, cardScheme) {
    this.#fileHandle = fileHandle;
    this.#resultWorkbook = resultWorkbook;
    this.#cardScheme = cardScheme;
  }

  static async open(fileHandle, cardScheme) {
    if (!fileHandle) {
      throw new Error("please select a book to save the results");
    }

    try {
      const file = await fileHandle.getFile();
      const arrayBuffer = await file.arrayBuffer(file);
      const workBook = await XLSX.read(arrayBuffer);
      return new ExcelExporter(fileHandle, workBook, cardScheme);
    } catch (error) {
      ("could not read the results workbook");
    }
  }

  appendResult(result, date) {
    const sortedMatching = sortMatching(result.matchingTransactions);
    const sortedPendingJournal = sortPendingJournal(result.unmatchingJournal);
    const sortedPendingPayment = sortPendingPayments(result.unmatchingPayments);

    const matchingRows = sortedMatching.map((row) => ({
      payment_date: toDateKey(
        excelSerialToDate(row.payment["Transaction Date DD:MM:YYYY"]),
      ),
      card: row.payment["Card Number"],
      payment_Channel: row.payment.Channel,
      payment_amount: row.payment["Transaction Amount"],
      posting_amount: row.revenue["PRINT_CASHIER_CREDIT"],
      variance:
        +row.revenue["PRINT_CASHIER_CREDIT"] -
        +row.payment["Transaction Amount"],
    }));

    const unmatchedPaymentRows = sortedPendingPayment.map((row) => ({
      date: toDateKey(excelSerialToDate(row["Transaction Date DD:MM:YYYY"])),
      card_number: row["Card Number"],
      Authorization_Code: row["Authorization Code"],
      Channel: row.Channel,
      Payment_amount: +row["Transaction Amount"],
    }));

    const unmatchedJournalRows = sortedPendingJournal.map((row) => ({
      Reference: row.REFERENCE ?? "no reference",
      Room: row.ROOM ?? "No room was assigned",
      Posted_on: row["BUSINESS_DATE"],
      Posting: +row["PRINT_CASHIER_CREDIT"],
    }));

    const maxRowCount = Math.max(
      matchingRows.length,
      unmatchedJournalRows.length,
      unmatchedPaymentRows.length,
    );

    const rows = Array.from({ length: maxRowCount }, (_, index) => ({
      ...(matchingRows[index] ?? {}),
      "-": " ",
      ...(unmatchedJournalRows[index] ?? {}),
      ".": " ",
      ...(unmatchedPaymentRows[index] ?? {}),
    }));

    const sheet = XLSX.utils.json_to_sheet(rows);
    const sheetName = toDateKey(excelSerialToDate(date));

    XLSX.utils.book_append_sheet(this.#resultWorkbook, sheet, sheetName);
  }

  async save() {
    if (!this.#resultWorkbook) {
      throw new Error("could not read the results workbook");
    }
    const permission = await this.#fileHandle.requestPermission({
      mode: "readwrite",
    });
    if (!permission) {
      throw new Error("write permission was denied");
    }

    const output = XLSX.write(this.#resultWorkbook, {
      bookType: "xlsx",
      type: "array",
    });

    const writable = await this.#fileHandle.createWritable();

    try {
      await writable.write(output);
    } finally {
      await writable.close();
    }
  }
}

class view {
  bindViewPendingTrnsactions(handler) {
    const pendingTransactionsBtn = document.getElementById("view-pending");
    pendingTransactionsBtn.addEventListener("click", handler);
  }

   createExpandedRow(transaction) {
    const fragment = document.createDocumentFragment();
    const headerRow = document.createElement("tr");
    const dataRow = document.createElement("tr");
    for (const key of getOrderedDetailKeys(transaction)) {
      const headerCell = document.createElement("th");
      const cell = document.createElement("td");
      headerCell.textContent = key;
      const format = DETAIL_FORMATTERS[key];
      cell.textContent = format ? format(transaction[key]) : transaction[key];
      headerRow.appendChild(headerCell);
      dataRow.appendChild(cell);
    }
    fragment.prepend(headerRow);
    fragment.appendChild(dataRow);
    return fragment;
  }

   renderExpandedRow(transaction) {
    const fragment = this.createExpandedRow(transaction);
    const expandedTable = document.querySelector("#expanded-transaction-table");
    expandedTable.replaceChildren(fragment);
  }

   openExpandedDialog() {
    document.querySelector("#expanded-transaction-dialog").showModal();
  }

   closeExpandedDialog() {
    document.querySelector("#expanded-transaction-dialog").close();
  }

  bindCloseModal(handler) {
    const closeModalBtn = document.getElementById("close-pending-dialog");
    closeModalBtn.addEventListener("click", handler);
  }

  bindCloseExpandedDialog(handler) {
    const closeExpandedBtn = document.getElementById("close-expanded-dialog");
    closeExpandedBtn.addEventListener("click", handler);
  }

  closePendingModal() {
    document.getElementById("pending-transactions-container").close();
  }

  createPendingTable(columns, transactions, group) {
    if (!Array.isArray(transactions)) {
      throw new Error("one or more pending transactions array is missing");
    }

    const headerRow = document.createElement("tr");
    const fragment = document.createDocumentFragment();

    let sortedTransactions;

    columns.forEach(({ lable }) => {
      const header = document.createElement("th");
      header.textContent = lable;
      header.classList.add("header");
      headerRow.appendChild(header);
    });

    if (transactions.length === 0) {
      const cell = document.createElement("td");
      const row = document.createElement("tr");
      cell.classList.add("empty-table");
      cell.colSpan = columns.length;
      cell.textContent = "No transactions Pending";
      row.appendChild(cell);
      fragment.appendChild(row);
      fragment.prepend(headerRow);
      return fragment;
    }

    group === "pendingPayments"
      ? (sortedTransactions = sortPendingPayments(transactions))
      : (sortedTransactions = sortPendingJournal(transactions));

    sortedTransactions.forEach((transaction) => {
      const row = document.createElement("tr");
      row.classList.add("table-row");
      row.dataset.row = "expandable";
      row.dataset.id = transaction.Pending_ID;
      row.dataset.group = group;
      columns.forEach(({ key, format }) => {
        const cell = document.createElement("td");
        cell.classList.add("table-cell");
        const dataFormat = format ? format(transaction[key]) : transaction[key];
        cell.textContent = dataFormat;
        row.appendChild(cell);
      });
      fragment.appendChild(row);
    });
    fragment.prepend(headerRow);
    return fragment;
  }

  renderPendingTable(group, transactions) {
    let table;
    let fragment;
    let columns;

    if (group === "pendingPayments") {
      table = document.getElementById("payments-table");
      columns = [
        {
          key: "Transaction Date DD:MM:YYYY",
          lable: "Transaction date",
          format: (value) => toDateKey(excelSerialToDate(value)),
        },
        { key: "Card Number", lable: "Card number" },
        { key: "Transaction Amount", lable: "Amount" },
        { key: "Authorization Code", lable: "Authorization Code" },
        { key: "Channel", lable: "Channel" },
      ];
      fragment = this.createPendingTable(columns, transactions, group);
    } else if (group === "pendingPostings") {
      table = document.getElementById("postings-table");
      columns = [
        {
          key: "BUSINESS_DATE",
          lable: "Posting date",
          format: (value) => toDateKey(value),
        },
        { key: "REFERENCE", lable: "Reference" },
        { key: "TRX_DESC", lable: "Code" },
        { key: "PRINT_CASHIER_CREDIT", lable: "Amount" },
      ];
      fragment = this.createPendingTable(columns, transactions, group);
    }

    table.replaceChildren(fragment);
  }
  openPendingDialog() {
    document.querySelector("#pending-transactions-container").showModal();
  }
}

class reconciliationController {
  constructor(view) {
    this.view = view;
  }

  initialize() {
    this.view.bindViewPendingTrnsactions(() => {
      const session = this.requireSession();
      this.view.renderPendingTable("pendingPayments", session.getPayments());
      this.view.renderPendingTable("pendingPostings", session.getPostings());
      this.view.openPendingDialog();
    });

    this.view.bindCloseModal(() => this.view.closePendingModal());
    this.view.bindCloseExpandedDialog(() => this.view.closeExpandedDialog());
  }

  requireSession() {
    if (!appState.reconcilliationData) {
      throw new Error("no session is open");
    }
    return appState.reconcilliationData;
  }
}

const controller = new reconciliationController(new view());
controller.initialize();

async function getWorkBooks() {
  const Journal = await Workbook.create("./excel/Journal.xlsx"); //will be uploaded by user later
  const Merchant = await Workbook.create("./excel/Merchant September.xlsx"); //will be uploaded by user later
  Journal.getReconSheet();
  Merchant.getReconSheet();
  return { Journal, Merchant };
}

async function openSession(fileHandle, data) {
  if (!data) {
    throw new Error("Could not read workbook");
  }
  return await ReconciliationSession.open(
    data.Journal,
    data.Merchant,
    fileHandle,
    CARD_SCHEMES.VISA, // will be selected by the user later
  );
}

document.addEventListener("click", async (e) => {
  const target = e.target;

  const uploadPendingButton = target.closest(
    '[data-selection="pending-transactions"]',
  );
  if (uploadPendingButton) {
    try {
      const [handle] = await window.showOpenFilePicker({
        multiple: false,
        types: [
          {
            description: "JSON file",
            accept: {
              "application/json": [".json"],
            },
          },
        ],
      });
      appState.reconcilliationData = await openSession(
        handle,
        appState.workBook,
      );
    } catch (error) {
      console.error(error.message);
    }
  }
  const uploadWorkBookButton = target.closest('[data-selection="work-book"]');

  if (uploadWorkBookButton) {
    appState.workBook = await getWorkBooks();
    console.log(appState.workBook);
    console.log("workbooks uploaded");
  }

  const selectDate = target.closest('[data-select="date"]');

  if (selectDate) {
    if (!appState.reconcilliationData || !appState.workBook) {
      throw new Error("please upload all files");
    }
    const dateListNoDuplicates = new Set();
    const avaliableDates = appState.workBook.Merchant.getRows();
    avaliableDates.map((row) =>
      dateListNoDuplicates.add(row["Posting Date DD:MM:YYYY"]),
    );
    const dateListSorted = Array.from(dateListNoDuplicates).sort(basicCompare);

    dateListSorted.forEach((date) => {
      const label = document.createElement("label");
      label.textContent = toDateKey(excelSerialToDate(date));
      const listItem = document.createElement("input");
      listItem.type = "radio";
      listItem.name = "listItemDate";
      listItem.dataset.excelSerial = date;
      label.appendChild(listItem);
      DOM.dateListContainer.appendChild(label);
    });

    DOM.ReconDateDialog.showModal();
  }

  const reconcileButton = target.closest('[data-action="confirm"]');
  if (reconcileButton) {
    // const dates = [
    //   46269, 46270, 46271, 46272, 46273, 46274, 46275, 46276, 46277, 46278,
    // ];
    await appState.reconcilliationData.backUp();
    const checkedDate = document.querySelector(
      'input[name="listItemDate"]:checked',
    );
    if (!checkedDate) {
      throw new Error("Please select a reconciliation date");
    }
    appState.results = appState.reconcilliationData.reconcile(
      checkedDate.dataset.excelSerial,
    );
    appState.resultsWorkBook.appendResult(
      appState.results,
      checkedDate.dataset.excelSerial,
    );
    console.log(
      `${toDateKey(excelSerialToDate(checkedDate.dataset.excelSerial))} Reconcilliation done. Result:`,
    );
    console.log(appState.results);
  }

  const downloadResultButton = target.closest('[data-download="results"]');

  if (downloadResultButton) {
    await appState.reconcilliationData.save();
    await appState.resultsWorkBook.save();
  }

  const uploadOutputButton = target.closest('[data-upload="output"]');

  if (uploadOutputButton) {
    try {
      const [outputHandle] = await window.showOpenFilePicker({
        multiple: false,
        types: [
          {
            description: "Excel workbook",
            accept: {
              "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet":
                [".xlsx"],
              "application/vnd.ms-excel": [".xls"],
              "application/vnd.ms-excel.sheet.macroEnabled.12": [".xlsm"],
            },
          },
        ],
      });

      appState.resultsWorkBook = await ExcelExporter.open(
        outputHandle,
        appState.sessionType,
      );

      console.log("Results workbook uploaded");
    } catch (error) {
      if (error.name !== "AbortError") {
        console.error(error.message);
      }
    }
  }

  const expandRow = target.closest('[data-row="expandable"]');

  if (expandRow) {
    const transactionId = expandRow.dataset.id;
    const transactionGroup = expandRow.dataset.group;
    const transaction = appState.reconcilliationData.getTransactionByPendingId(
      transactionId,
      transactionGroup,
    );

    controller.view.renderExpandedRow(transaction)
    controller.view.openExpandedDialog()
  }
});
