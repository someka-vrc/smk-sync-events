/** 補助関数: イベントシートのURL/Xペア列定義と入力値を検証する */
function validateEventPairColumnsAndRows_(eventColumns: EventColumn[], eventsRows: CellValue[][]): void {
  const pairContexts: PairColumnContext[] = [];
  const visited: Record<number, boolean> = {};
  const errorMessages: string[] = [];

  for (let i = 0; i < eventColumns.length; i++) {
    const column = eventColumns[i];
    if (!column || !column.key || !isPairType_(column.type) || visited[i]) {
      continue;
    }

    const pairIndex = findAdjacentPairColumnIndex_(eventColumns, i);
    if (pairIndex < 0) {
      errorMessages.push(buildUnpairedColumnMessage_(column));
      visited[i] = true;
      continue;
    }

    visited[i] = true;
    visited[pairIndex] = true;

    pairContexts.push({
      key: column.key,
      leftColumn: column,
      rightColumn: eventColumns[pairIndex]
    });
  }

  pairContexts.forEach(function (pairContext) {
    eventsRows.forEach(function (row, rowIndex) {
      const leftValue = normalizeCellText_(row[pairContext.leftColumn.columnIndex]);
      const rightValue = normalizeCellText_(row[pairContext.rightColumn.columnIndex]);
      if (!leftValue && !rightValue) {
        return;
      }
      if (leftValue && rightValue) {
        return;
      }

      const rowNumber = EVENT_MASTER_DATA_START_ROW + rowIndex;
      errorMessages.push(buildHalfFilledPairMessage_(pairContext, rowNumber, leftValue, rightValue));
    });
  });

  if (errorMessages.length > 0) {
    errorMessages.forEach(function (message) {
      log("  " + message);
    });
    throwInputValidationError_();
  }
}

/** 補助関数: URL/Xペア型かどうかを返す */
function isPairType_(type: string): boolean {
  return ["linkText", "linkUrl", "xName", "xId"].includes(type);
}

/** 補助関数: 指定列の隣接列にペア定義がある場合はそのインデックスを返す */
function findAdjacentPairColumnIndex_(eventColumns: EventColumn[], index: number): number {
  const column = eventColumns[index];
  const expectedPairType = getExpectedPairType_(column.type);
  if (!expectedPairType) {
    return -1;
  }

  const prevColumn = eventColumns[index - 1];
  if (prevColumn && prevColumn.key === column.key && prevColumn.type === expectedPairType) {
    return index - 1;
  }

  const nextColumn = eventColumns[index + 1];
  if (nextColumn && nextColumn.key === column.key && nextColumn.type === expectedPairType) {
    return index + 1;
  }

  return -1;
}

/** 補助関数: 対になる型を返す */
function getExpectedPairType_(type: string): string {
  if (type === "linkText") {
    return "linkUrl";
  }
  if (type === "linkUrl") {
    return "linkText";
  }
  if (type === "xName") {
    return "xId";
  }
  if (type === "xId") {
    return "xName";
  }
  return "";
}

/** 補助関数: 列定義がペア不成立のときのログ文言を返す */
function buildUnpairedColumnMessage_(column: EventColumn): string {
  const columnNo = column.columnIndex + 1;
  return "イベントシートの列定義不正: " + column.key + "（" + column.type + " / " + columnNo + "列目）に対応するペア列が隣接していません。";
}

/** 補助関数: 片側未入力のペアに対するログ文言を返す */
function buildHalfFilledPairMessage_(pairContext: PairColumnContext, rowNumber: number, leftValue: string, rightValue: string): string {
  const leftType = pairContext.leftColumn.type;
  const rightType = pairContext.rightColumn.type;

  if (!leftValue) {
    return "イベントシート " + rowNumber + "行目: 「" + pairContext.key + "」の " + leftType + " が未入力です。（" + rightType + " のみ入力されています）";
  }

  return "イベントシート " + rowNumber + "行目: 「" + pairContext.key + "」の " + rightType + " が未入力です。（" + leftType + " のみ入力されています）";
}

