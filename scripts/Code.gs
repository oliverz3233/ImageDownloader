/**
 * Renders the homepage card for the add-on in Google Docs.
 */
function onDocsHomepage() {
  return buildHomepageCard();
}

/**
 * Builds the homepage card.
 */
function buildHomepageCard() {
  var card = CardService.newCardBuilder()
    .setHeader(CardService.newCardHeader().setTitle('Image Downloader'))
    .addSection(
      CardService.newCardSection()
        .addWidget(CardService.newTextParagraph()
                   .setText('Click the button below to find and download all images from this document.'))
        .addWidget(
          CardService.newButtonSet().addButton(
            CardService.newTextButton()
              .setText('Download Images')
              .setOnClickAction(CardService.newAction()
                                 .setFunctionName('downloadImagesAction'))
          )
        )
    )
    .build();
  return card;
}

/**
 * Action triggered when user clicks "Download Images".
 * Returns a new card showing the images or a notification if none found.
 */
function downloadImagesAction() {
  var images = getImages(); // Extract images from document

  if (images.length === 0) {
    return CardService.newActionResponseBuilder()
      .setNotification(
        CardService.newNotification().setText('No images were found in the document.')
      )
      .build();
  }

  // Build a new card to display images
  var section = CardService.newCardSection();
  images.forEach(function(img, index) {
    // Each image will be displayed as an inline image on the card
    section.addWidget(
      CardService.newImage()
        .setAltText(img.name)
        .setImageUrl('data:' + img.type + ';base64,' + img.data)
    );
  });

  var card = CardService.newCardBuilder()
    .setHeader(CardService.newCardHeader().setTitle('Found ' + images.length + ' images'))
    .addSection(section)
    .build();

  return CardService.newActionResponseBuilder()
    .setNavigation(CardService.newNavigation().pushCard(card))
    .build();
}

/**
 * Extracts all inline images from the current Google Doc.
 * Returns an array of objects: {name, type, data}.
 */
function getImages() {
  try {
    var body = DocumentApp.getActiveDocument().getBody();
    var images = [];
    var totalElements = body.getNumChildren();

    for (var i = 0; i < totalElements; i++) {
      var element = body.getChild(i);
      if (element.getType() === DocumentApp.ElementType.PARAGRAPH) {
        var p = element.asParagraph();
        for (var j = 0; j < p.getNumChildren(); j++) {
          var child = p.getChild(j);
          if (child.getType() === DocumentApp.ElementType.INLINE_IMAGE) {
            var blob = child.asInlineImage().getBlob();
            images.push({
              name: 'image_' + i + '_' + j + '.png',
              type: blob.getContentType(),
              data: Utilities.base64Encode(blob.getBytes())
            });
          }
        }
      }
    }
    return images;
  } catch (err) {
    Logger.log('❌ Error in getImages: ' + err.message);
    return [];
  }
}
