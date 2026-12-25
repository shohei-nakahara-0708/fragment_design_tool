(async () => {

  /** スワイプ閾値 */
  const SWIPE_THRESHOLD = 100;

  /**
   * Veeva APIリクエストの実行
   */
  function runAPIRequest(request) {
    console.log('runAPIRequest:', request);
    window?.webkit?.messageHandlers?.veeva.postMessage({'message': request});
  }

  /**
   * 次のスライドへ移動
   */
  function nextSlide() {
    console.log('nextSlide');
    runAPIRequest('veeva:nextSlide()');
  }

  /**
   * 前のスライドへ移動
   */
  function prevSlide() {
    console.log('prevSlide');
    runAPIRequest('veeva:prevSlide()');
  }

  /**
   * スワイプイベントのセットアップ
   */
  function setupSwipeEventsForBody() {
    let startX = 0;
    document.body.addEventListener('pointerdown', (event) => (startX = event.clientX));
    document.body.addEventListener('pointerup', (event) => {
      const deltaX = event.clientX - startX;
      if (Math.abs(deltaX) > SWIPE_THRESHOLD) deltaX > 0 ? prevSlide() : nextSlide();
    });
  }

  /**
   * 動画の表示サイズと標準コントロールを設定
   */
  function setupVideo() {
    const video = document.querySelector('#main-video');
    const area = video?.closest('.app-main');
    if (!video || !area) return;

    // シークなどの操作をスライド移動に伝えない。
    ['pointerdown', 'pointerup'].forEach((type) => {
      video.addEventListener(type, (event) => event.stopPropagation());
    });

    function fitVideo() {
      if (!video.videoWidth || !video.videoHeight) return;
      const bounds = area.getBoundingClientRect();
      const style = getComputedStyle(video);
      const availableWidth = bounds.width - parseFloat(style.marginLeft) - parseFloat(style.marginRight);
      const availableHeight = bounds.height - parseFloat(style.marginTop) - parseFloat(style.marginBottom);
      if (availableWidth <= 0 || availableHeight <= 0) return;

      // 元サイズを上限に縮小し、要素の枠自体を映像と同じ縦横比にする。
      const scale = Math.min(1, availableWidth / video.videoWidth, availableHeight / video.videoHeight);
      video.style.width = `${video.videoWidth * scale}px`;
      video.style.height = `${video.videoHeight * scale}px`;
    }

    video.addEventListener('loadedmetadata', fitVideo);
    video.addEventListener('resize', fitVideo);
    window.addEventListener('resize', fitVideo);
    if (typeof ResizeObserver !== 'undefined') {
      const observer = new ResizeObserver(fitVideo);
      observer.observe(area);
    }
    fitVideo();
  }

  setupVideo();

  /**
   * アプリの初期化
   */
  let initializeApp;
  try {
    // shared.js から initializeApp をインポート
    const shared = await import('../shared/js/shared.js');
    initializeApp = shared.initializeApp;
  } catch (e) {
    // shared.js のインポートに失敗した場合、ローカルで初期化を行う
    initializeApp = () => setupSwipeEventsForBody();
  }
  // アプリの初期化を実行
  initializeApp();

})();