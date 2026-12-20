function authorizeServices() {
  const ss = SpreadsheetApp.openById(
    '1rs1hjipiqM-XznkJU5wZa4BqD54LnuFoJvv2WiGwGEw'
  );

  ss.getSheets();
  MailApp.getRemainingDailyQuota();

  Logger.log('Izin berhasil diperiksa');
}
