(function ($) {
    'use strict';

    if (!$ || !$.fn.select2) {
        return;
    }

    var searchPlaceholder = 'ابحث...';
    var noResultsText = 'لا توجد نتائج';
    var searchingText = 'جارٍ البحث...';
    var pendingRefresh = [];
    var refreshTimer = null;

    // Match like the Create screen vendor search: ignore Arabic letter
    // variants (أ/إ/آ، ى، ة) and diacritics while filtering options.
    function normalizeSearchText(text) {
        return (text || '').toString()
            .replace(/[أإآ]/g, 'ا')
            .replace(/ى/g, 'ي')
            .replace(/ة/g, 'ه')
            .replace(/[\u064B-\u0652]/g, '')
            .trim()
            .toLowerCase();
    }

    function searchMatcher(params, data) {
        if (!params.term || !params.term.trim()) {
            return data;
        }
        if (data.children && data.children.length) {
            var copy = $.extend(true, {}, data);
            copy.children = [];
            for (var i = 0; i < data.children.length; i++) {
                var matchedChild = searchMatcher(params, data.children[i]);
                if (matchedChild) {
                    copy.children.push(matchedChild);
                }
            }
            return copy.children.length ? copy : null;
        }
        return normalizeSearchText(data.text).indexOf(normalizeSearchText(params.term)) !== -1 ? data : null;
    }

    // Size a Select2 dropdown to its displayed text (selected value or
    // placeholder), clamped to its parent width. The popup itself uses
    // dropdownAutoWidth so long options remain fully readable.
    var measureCanvas = null;
    function measureTextWidth(text, font) {
        if (!measureCanvas) {
            measureCanvas = document.createElement('canvas');
        }
        var ctx = measureCanvas.getContext('2d');
        ctx.font = font;
        return ctx.measureText(text).width;
    }

    function fitSelectWidth($select) {
        if (!$select || !$select.hasClass('select2-hidden-accessible')) {
            return;
        }
        var $container = $select.next('.select2-container');
        if (!$container.length) {
            $container = $select.siblings('.select2-container').first();
        }
        if (!$container.length) {
            return;
        }
        var $rendered = $container.find('.select2-selection__rendered');
        var text = ($rendered.text() || '').trim() || ($select.find('option:selected').text() || '').trim();
        var style = $rendered.length ? window.getComputedStyle($rendered[0]) : window.getComputedStyle($select[0]);
        var font = [style.fontWeight, style.fontSize, style.fontFamily].join(' ');
        var parentWidth = $select.parent().width() || 0;
        var width = Math.ceil(measureTextWidth(text, font)) + 54;
        width = Math.max(150, width);
        if (parentWidth) {
            width = Math.min(width, parentWidth);
        }
        $container.css('width', width + 'px');
    }

    function fitAllSelectWidths() {
        $('select.select2-hidden-accessible').each(function () {
            fitSelectWidth($(this));
        });
    }

    function isNoSearch($select) {
        return $select.data('no-search') === true || $select.attr('data-no-search') === 'true';
    }

    function placeholderFor($select) {
        var explicitPlaceholder = $select.data('placeholder') || $select.attr('placeholder');
        if (explicitPlaceholder) {
            return explicitPlaceholder;
        }

        var firstOptionText = $select.find('option').first().text().trim();
        return firstOptionText || searchPlaceholder;
    }

    function initSelect(select) {
        var $select = $(select);
        if (!$select.is('select') || isNoSearch($select)) {
            return;
        }
        if ($select.hasClass('select2-hidden-accessible')) {
            fitSelectWidth($select);
            return;
        }

        $select.select2({
            width: '100%',
            dropdownAutoWidth: true,
            minimumResultsForSearch: 0,
            allowClear: !$select.prop('required') && !$select.prop('disabled'),
            placeholder: placeholderFor($select),
            matcher: searchMatcher,
            language: {
                noResults: function () { return noResultsText; },
                searching: function () { return searchingText; }
            }
        });

        $select.off('change.fitWidth').on('change.fitWidth', function () {
            setTimeout(function () { fitSelectWidth($select); }, 0);
        });
        fitSelectWidth($select);
    }

    function initAll(root) {
        var $root = $(root || document);
        if ($root.is('select')) {
            initSelect($root[0]);
        }
        $root.find('select').each(function () {
            initSelect(this);
        });
    }

    function refreshSelect(select) {
        var $select = $(select);
        if ($select.hasClass('select2-hidden-accessible')) {
            $select.select2('destroy');
        }
        initSelect(select);
    }

    function scheduleRefresh(select) {
        if (!select || pendingRefresh.indexOf(select) !== -1) {
            return;
        }
        pendingRefresh.push(select);
        if (refreshTimer) {
            clearTimeout(refreshTimer);
        }
        refreshTimer = setTimeout(function () {
            var toRefresh = pendingRefresh.slice();
            pendingRefresh = [];
            refreshTimer = null;
            toRefresh.forEach(refreshSelect);
        }, 0);
    }

    // Public helper for pages that add options dynamically.
    window.refreshSearchableDropdowns = function (root) {
        initAll(root || document);
    };

    $(function () {
        initAll(document);
        if (document.fonts && document.fonts.ready) {
            document.fonts.ready.then(function () { fitAllSelectWidths(); });
        }
    });

    // Refit after viewport changes so fitted widths stay within their cells.
    var fitResizeTimer = null;
    $(window).on('resize', function () {
        if (fitResizeTimer) {
            clearTimeout(fitResizeTimer);
        }
        fitResizeTimer = setTimeout(fitAllSelectWidths, 180);
    });

    // Keep dropdowns searchable when vendors/invoices/options are loaded dynamically.
    if (window.MutationObserver) {
        var observer = new MutationObserver(function (mutations) {
            mutations.forEach(function (mutation) {
                var target = mutation.target;
                if (target && target.tagName === 'OPTION' && target.parentNode) {
                    scheduleRefresh(target.parentNode);
                }
                if (target && target.tagName === 'SELECT') {
                    scheduleRefresh(target);
                }

                $(mutation.addedNodes).add($(mutation.removedNodes)).each(function () {
                    if (this.tagName === 'SELECT') {
                        scheduleRefresh(this);
                    } else if (this.tagName === 'OPTION' && this.parentNode) {
                        scheduleRefresh(this.parentNode);
                    } else if (this.querySelectorAll) {
                        $(this).find('select').each(function () { scheduleRefresh(this); });
                    }
                });
            });
        });

        observer.observe(document.body, { childList: true, subtree: true });
    }
})(window.jQuery);
