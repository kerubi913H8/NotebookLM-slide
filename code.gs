/**
 * ============================================
 * NotebookLM PDF → Google Slides 変換ツール
 * Phase 1+2: 背景画像 + OCRテキストボックス
 * ============================================
 * 
 * 【セットアップ手順】
 * 1. Google Apps Script (https://script.google.com) で新規プロジェクト作成
 * 2. このファイルの内容を「コード.gs」に貼り付け
 * 3. 新しいHTMLファイルを追加（＋ → HTML → 名前を「Index」にする）
 * 4. Index.html の内容を貼り付け
 * 5.「サービス」から「Drive API」(v2) を追加 ★重要★
 *    - 左メニューの「＋」→「Drive API」→ バージョン v2 → 追加
 * 6.「デプロイ」→「新しいデプロイ」→ 種類:「ウェブアプリ」
 *    - 実行ユーザー: 自分
 *    - アクセス: 「全員」または「組織内の全員」
 * 7. デプロイURLを同僚に共有
 */


// ===== 設定 =====
var CONFIG = {
  OUTPUT_FOLDER_NAME: 'NotebookLM_Slides',
  // テキストボックスの配置設定
  TEXT_BOX_LEFT: 20,          // 左端からの距離（pt）
  TEXT_BOX_WIDTH: 680,        // テキストボックスの幅（pt）
  TEXT_BOX_FONT_SIZE: 10,     // フォントサイズ
  TEXT_BOX_HEIGHT: 80,        // テキストボックスの高さ（pt）
  TEXT_BOX_BOTTOM_MARGIN: 10, // 下端からのマージン（pt）
};


// ===== Web App エントリポイント =====

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('NotebookLM → Googleスライド変換')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}


// ===== プレゼンテーション作成 =====

/**
 * 新しいプレゼンテーションを作成
 */
function createPresentation(title) {
  var presentation = SlidesApp.create(title);
  
  // デフォルトスライドを削除
  var slides = presentation.getSlides();
  if (slides.length > 0) {
    slides[0].remove();
  }
  
  return {
    id: presentation.getId(),
    url: presentation.getUrl()
  };
}


// ===== スライド追加（背景画像のみ） =====

/**
 * 背景画像付きスライドを追加
 */
function addSlideWithBackground(presentationId, imageBase64, pageNumber) {
  try {
    var presentation = SlidesApp.openById(presentationId);
    var slide = presentation.appendSlide(SlidesApp.PredefinedLayout.BLANK);
    
    var imageBlob = Utilities.newBlob(
      Utilities.base64Decode(imageBase64),
      'image/png',
      'page_' + pageNumber + '.png'
    );
    
    slide.getBackground().setPictureFill(imageBlob);
    
    return { success: true, pageNumber: pageNumber };
  } catch (e) {
    return { success: false, pageNumber: pageNumber, error: e.message };
  }
}


// ===== OCR処理 =====

/**
 * PDFをGoogleドキュメントに変換してOCRテキストを取得
 * @param {string} pdfBase64 - PDFファイルのBase64データ
 * @param {string} fileName - 元のファイル名
 * @returns {Object} - {success, pages: [string]}
 */
function extractTextWithOCR(pdfBase64, fileName) {
  var tempDocId = null;
  var tempFileId = null;
  
  try {
    // Base64 → Blob
    var pdfBlob = Utilities.newBlob(
      Utilities.base64Decode(pdfBase64),
      'application/pdf',
      fileName
    );
    
    // Drive API v2 でPDFをGoogleドキュメントに変換（OCR付き）
    var resource = {
      title: '【OCR一時】' + fileName,
      mimeType: 'application/vnd.google-apps.document'
    };
    
    var options = {
      ocr: true,
      ocrLanguage: 'ja'
    };
    
    var docFile = Drive.Files.insert(resource, pdfBlob, options);
    tempDocId = docFile.id;
    
    // Googleドキュメントからテキスト取得
    var doc = DocumentApp.openById(tempDocId);
    var body = doc.getBody();
    var fullText = body.getText();
    
    // ページ区切りでテキストを分割
    var pages = splitTextByPages_(body, fullText);
    
    Logger.log('OCR完了: ' + pages.length + 'ページ分のテキスト取得');
    
    return { success: true, pages: pages };
    
  } catch (e) {
    Logger.log('OCRエラー: ' + e.message);
    return { success: false, error: e.message, pages: [] };
    
  } finally {
    // 一時ファイルを削除
    try {
      if (tempDocId) {
        DriveApp.getFileById(tempDocId).setTrashed(true);
      }
    } catch (cleanupErr) {
      Logger.log('一時ファイル削除エラー: ' + cleanupErr.message);
    }
  }
}


/**
 * Googleドキュメントのテキストをページごとに分割
 * GoogleドキュメントのOCR変換では、ページ区切りが入る
 */
function splitTextByPages_(body, fullText) {
  var pages = [];
  var numChildren = body.getNumChildren();
  var currentPageText = '';
  
  for (var i = 0; i < numChildren; i++) {
    var child = body.getChild(i);
    var type = child.getType();
    
    if (type === DocumentApp.ElementType.PAGE_BREAK) {
      // ページ区切りを検出
      if (currentPageText.trim()) {
        pages.push(currentPageText.trim());
      }
      currentPageText = '';
    } else if (type === DocumentApp.ElementType.PARAGRAPH) {
      var para = child.asParagraph();
      var text = para.getText();
      
      // 段落内にページ区切りがないかチェック
      var numParaChildren = para.getNumChildren();
      var hasPageBreak = false;
      
      for (var j = 0; j < numParaChildren; j++) {
        try {
          var paraChild = para.getChild(j);
          if (paraChild.getType() === DocumentApp.ElementType.PAGE_BREAK) {
            hasPageBreak = true;
            break;
          }
        } catch (e) {
          // 無視
        }
      }
      
      if (hasPageBreak) {
        if (currentPageText.trim()) {
          pages.push(currentPageText.trim());
        }
        currentPageText = text + '\n';
      } else {
        currentPageText += text + '\n';
      }
    } else if (type === DocumentApp.ElementType.LIST_ITEM) {
      currentPageText += child.asListItem().getText() + '\n';
    }
  }
  
  // 最後のページ
  if (currentPageText.trim()) {
    pages.push(currentPageText.trim());
  }
  
  // ページが1つもない場合（区切りなし）→ 全テキストを均等分割
  if (pages.length === 0 && fullText.trim()) {
    pages = [fullText.trim()];
  }
  
  return pages;
}


// ===== テキストボックス追加 =====

/**
 * 既存スライドにテキストボックスを追加（下部配置）
 * @param {string} presentationId
 * @param {number} slideIndex - 0始まりのスライドインデックス
 * @param {string} text - テキスト内容
 * @returns {Object}
 */
function addTextBoxToSlide(presentationId, slideIndex, text) {
  try {
    if (!text || text.trim() === '') {
      return { success: true, slideIndex: slideIndex, skipped: true };
    }
    
    var presentation = SlidesApp.openById(presentationId);
    var slides = presentation.getSlides();
    
    if (slideIndex >= slides.length) {
      return { success: false, slideIndex: slideIndex, error: 'スライドが見つかりません' };
    }
    
    var slide = slides[slideIndex];
    var pageHeight = presentation.getPageHeight();
    
    // テキストが長い場合は要約（スライドに収まるように）
    var displayText = text;
    if (displayText.length > 300) {
      displayText = displayText.substring(0, 297) + '...';
    }
    
    // テキストボックスの位置計算（スライド下部）
    var boxY = pageHeight - CONFIG.TEXT_BOX_HEIGHT - CONFIG.TEXT_BOX_BOTTOM_MARGIN;
    
    // テキストボックスを追加
    var textBox = slide.insertTextBox(
      displayText,
      CONFIG.TEXT_BOX_LEFT,
      boxY,
      CONFIG.TEXT_BOX_WIDTH,
      CONFIG.TEXT_BOX_HEIGHT
    );
    
    // スタイル設定
    var textRange = textBox.getText();
    var style = textRange.getTextStyle();
    style.setFontSize(CONFIG.TEXT_BOX_FONT_SIZE);
    style.setForegroundColor('#333333');
    
    // 白背景（半透明）で元のテキストを隠す
    textBox.getFill().setSolidFill('#FFFFFF', 0.9);
    textBox.getBorder().setWeight(0.5);
    textBox.getBorder().getLineFill().setSolidFill('#CCCCCC');
    
    // テキストの配置
    textBox.setContentAlignment(SlidesApp.ContentAlignment.TOP);
    
    return { success: true, slideIndex: slideIndex };
    
  } catch (e) {
    Logger.log('テキストボックス追加エラー (スライド ' + slideIndex + '): ' + e.message);
    return { success: false, slideIndex: slideIndex, error: e.message };
  }
}


// ===== 出力フォルダ移動 =====

function moveToOutputFolder(presentationId) {
  try {
    var outputFolder = getOrCreateFolder_(CONFIG.OUTPUT_FOLDER_NAME);
    var file = DriveApp.getFileById(presentationId);
    
    outputFolder.addFile(file);
    
    var parents = file.getParents();
    while (parents.hasNext()) {
      var parent = parents.next();
      if (parent.getId() !== outputFolder.getId()) {
        parent.removeFile(file);
      }
    }
    
    return { success: true, folderId: outputFolder.getId() };
  } catch (e) {
    return { success: false, error: e.message };
  }
}


// ===== ユーティリティ =====

function getOrCreateFolder_(folderName) {
  var folders = DriveApp.getFoldersByName(folderName);
  if (folders.hasNext()) {
    return folders.next();
  }
  return DriveApp.createFolder(folderName);
}