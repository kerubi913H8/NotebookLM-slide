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


// ===== Cloud Vision API =====

/**
 * Cloud Vision APIの結果を使ってスライドに追加
 */
function addSlideWithAdvancedReconstruction(presentationId, imageBase64, apiKey, pageNumber) {
  try {
    // 1. まず背景画像としてスライドを追加
    var result = addSlideWithBackground(presentationId, imageBase64, pageNumber);
    if (!result.success) {
      throw new Error(result.error);
    }
    
    // 2. Cloud Vision APIでテキスト座標を取得
    var ocrData = callCloudVisionAPI_(imageBase64, apiKey);
    if (!ocrData || !ocrData.responses || ocrData.responses.length === 0) {
      return { success: true, pageNumber: pageNumber, warning: 'OCRデータなし' };
    }
    
    var textAnnotations = ocrData.responses[0].textAnnotations;
    if (!textAnnotations || textAnnotations.length < 2) {
      // テキストがない場合 (index 0 is full text, 1+ are words/blocks? Actually usually fullTextAnnotation is better but let's see)
      return { success: true, pageNumber: pageNumber, warning: 'テキスト検出なし' };
    }

    // 3. スライドにテキストボックスを重ねる
    var presentation = SlidesApp.openById(presentationId);
    var slides = presentation.getSlides();
    var slide = slides[slides.length - 1]; // 最後に追加されたスライド
    var pageWidth = presentation.getPageWidth();
    var pageHeight = presentation.getPageHeight();
    
    // Cloud Visionの座標系は画像のピクセル数。スライドのサイズ(pt)に合わせる必要あり。
    // fullTextAnnotation.pages[0].width/height が画像のサイズ
    var fullTextAnnotation = ocrData.responses[0].fullTextAnnotation;
    if (!fullTextAnnotation || !fullTextAnnotation.pages || fullTextAnnotation.pages.length === 0) {
       return { success: true, pageNumber: pageNumber };
    }
    
    var imgWidth = fullTextAnnotation.pages[0].width;
    var imgHeight = fullTextAnnotation.pages[0].height;
    var scaleX = pageWidth / imgWidth;
    var scaleY = pageHeight / imgHeight;

    // ブロックごとに処理
    var blocks = fullTextAnnotation.pages[0].blocks;
    for (var i = 0; i < blocks.length; i++) {
      var block = blocks[i];
      var boxText = "";
      
      // パラグラフ -> ワード -> シンボル を結合
      for (var j = 0; j < block.paragraphs.length; j++) {
        var para = block.paragraphs[j];
        for (var k = 0; k < para.words.length; k++) {
          var word = para.words[k];
          for (var l = 0; l < word.symbols.length; l++) {
            boxText += word.symbols[l].text;
            if (word.symbols[l].property && word.symbols[l].property.detectedBreak) {
               // 改行やスペースの処理
               var breakType = word.symbols[l].property.detectedBreak.type;
               if (breakType === 'SPACE') boxText += ' ';
               if (breakType === 'EOL_SURE_SPACE' || breakType === 'LINE_BREAK') boxText += '\n';
            }
          }
        }
      }
      
      if (!boxText.trim()) continue;

      // バウンディングボックス計算
      var vertices = block.boundingBox.vertices;
      // verticesは4点。左上(min_x, min_y)と右下(max_x, max_y)を求める
      var xs = vertices.map(function(v) { return v.x || 0; });
      var ys = vertices.map(function(v) { return v.y || 0; });
      var minX = Math.min.apply(null, xs);
      var maxX = Math.max.apply(null, xs);
      var minY = Math.min.apply(null, ys);
      var maxY = Math.max.apply(null, ys);
      
      var x = minX * scaleX;
      var y = minY * scaleY;
      var w = (maxX - minX) * scaleX;
      var h = (maxY - minY) * scaleY;
      
      // テキストボックス作成
      // 微調整: 完全にピッタリだと文字が溢れることがあるので少し余裕を持たせる？
      // あるいは、背景色をつけて元の文字を隠す
      var textBox = slide.insertTextBox(boxText, x, y, w, h + 2); // 若干高さを足す
      
      var style = textBox.getText().getTextStyle();
      style.setFontSize(10); // 仮のサイズ。本当は高さから推測したいが難しい
      style.setForegroundColor('#000000');
      
      // 背景色を白（不透明）にして元の文字を隠す
      textBox.getFill().setSolidFill('#FFFFFF');
      
      //枠線なし
      textBox.getBorder().setTransparent();
      
      // 文字サイズ自動調整（簡易的）
      // 高さに対してある程度フィットさせる
      var estFontSize = (h / boxText.split('\n').length) * 0.7; 
      if (estFontSize < 6) estFontSize = 6;
      if (estFontSize > 100) estFontSize = 100;
      style.setFontSize(estFontSize);
    }
    
    return { success: true, pageNumber: pageNumber };
  } catch (e) {
    return { success: false, pageNumber: pageNumber, error: e.message };
  }
}

/**
 * Cloud Vision API 呼び出し
 */
function callCloudVisionAPI_(imageBase64, apiKey) {
  var url = 'https://vision.googleapis.com/v1/images:annotate?key=' + apiKey;
  
  var payload = {
    requests: [
      {
        image: {
          content: imageBase64
        },
        features: [
          {
            type: "TEXT_DETECTION" // DOCUMENT_TEXT_DETECTION の方が詳細だが、TEXT_DETECTIONで十分な場合も
          }
        ]
      }
    ]
  };
  
  var options = {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  };
  
  var response = UrlFetchApp.fetch(url, options);
  var json = JSON.parse(response.getContentText());
  
  if (json.error) {
    throw new Error('Cloud Vision API Error: ' + json.error.message);
  }
  
  return json;
}