import React, { useState, useEffect, useRef, useMemo } from 'react';
import { createPortal } from 'react-dom';
import {
    filterAndRankOptions,
    type AllowedTargetOption,
    type RecommendedMatch,
} from '../utils/reviewValidation';

export interface SearchableOptionSelectProps {
    value: string;
    onChange: (value: string) => void;
    options: AllowedTargetOption[];
    placeholder?: string;
    searchPlaceholder?: string;
    recommendedMatch?: RecommendedMatch | null;
    allowClear?: boolean;
    clearValue?: string;
    clearLabel?: string;
    variant?: 'default' | 'error';
    className?: string;
    disabled?: boolean;
    emptyText?: string;
}

export const SearchableOptionSelect: React.FC<SearchableOptionSelectProps> = ({
    value,
    onChange,
    options,
    placeholder = 'Select option...',
    searchPlaceholder = 'Type to search...',
    recommendedMatch = null,
    allowClear = false,
    clearValue = '__CLEAR__',
    clearLabel = '-- Clear / Remove value --',
    variant = 'default',
    className = '',
    disabled = false,
    emptyText = 'No matching options found',
}) => {
    const [isOpen, setIsOpen] = useState(false);
    const [query, setQuery] = useState('');
    const [highlightedIdx, setHighlightedIdx] = useState(0);
    const [menuPos, setMenuPos] = useState<{
        top?: number;
        bottom?: number;
        left: number;
        width: number;
        maxHeight: number;
    } | null>(null);

    const triggerRef = useRef<HTMLButtonElement>(null);
    const menuRef = useRef<HTMLDivElement>(null);
    const searchInputRef = useRef<HTMLInputElement>(null);

    const filteredOptions = useMemo(
        () => filterAndRankOptions(query, options, recommendedMatch?.value),
        [query, options, recommendedMatch]
    );

    const selectedOption = useMemo(
        () => options.find((o) => o.value === value),
        [options, value]
    );

    const updatePosition = () => {
        if (!triggerRef.current) return;
        const rect = triggerRef.current.getBoundingClientRect();
        const viewportH = window.innerHeight;
        const viewportW = window.innerWidth;
        const spaceBelow = viewportH - rect.bottom - 8;
        const spaceAbove = rect.top - 8;
        const desiredWidth = Math.max(rect.width, 250);
        const clampedLeft = Math.min(rect.left, Math.max(8, viewportW - desiredWidth - 8));

        if (spaceBelow >= 220 || spaceBelow >= spaceAbove) {
            setMenuPos({
                top: rect.bottom + 4,
                left: clampedLeft,
                width: desiredWidth,
                maxHeight: Math.min(280, Math.max(150, spaceBelow)),
            });
        } else {
            setMenuPos({
                bottom: viewportH - rect.top + 4,
                left: clampedLeft,
                width: desiredWidth,
                maxHeight: Math.min(280, Math.max(150, spaceAbove)),
            });
        }
    };

    useEffect(() => {
        if (!isOpen) return;
        updatePosition();
        setHighlightedIdx(0);

        const raf = requestAnimationFrame(() => {
            searchInputRef.current?.focus();
        });

        const handleOutside = (e: MouseEvent) => {
            const target = e.target as Node;
            if (
                triggerRef.current?.contains(target) ||
                menuRef.current?.contains(target)
            ) {
                return;
            }
            setIsOpen(false);
        };

        const handleKey = (e: KeyboardEvent) => {
            if (e.key === 'Escape') {
                setIsOpen(false);
                triggerRef.current?.focus();
            }
        };

        const handleReposition = () => updatePosition();

        document.addEventListener('mousedown', handleOutside);
        document.addEventListener('keydown', handleKey);
        window.addEventListener('scroll', handleReposition, true);
        window.addEventListener('resize', handleReposition);

        return () => {
            cancelAnimationFrame(raf);
            document.removeEventListener('mousedown', handleOutside);
            document.removeEventListener('keydown', handleKey);
            window.removeEventListener('scroll', handleReposition, true);
            window.removeEventListener('resize', handleReposition);
        };
    }, [isOpen]);

    const handleSelect = (val: string) => {
        onChange(val);
        setIsOpen(false);
        setQuery('');
    };

    const handleSearchKeyDown = (e: React.KeyboardEvent<HTMLInputElement>) => {
        if (e.key === 'ArrowDown') {
            e.preventDefault();
            setHighlightedIdx((prev) =>
                filteredOptions.length > 0 ? Math.min(prev + 1, filteredOptions.length - 1) : 0
            );
        } else if (e.key === 'ArrowUp') {
            e.preventDefault();
            setHighlightedIdx((prev) => Math.max(prev - 1, 0));
        } else if (e.key === 'Enter') {
            e.preventDefault();
            if (filteredOptions[highlightedIdx]) {
                handleSelect(filteredOptions[highlightedIdx].value);
            }
        }
    };

    const displayLabel =
        value === clearValue && allowClear
            ? clearLabel
            : selectedOption
            ? selectedOption.badge
                ? `${selectedOption.label} (${selectedOption.badge})`
                : selectedOption.label
            : value || placeholder;

    const isPlaceholder = !value && !selectedOption;

    const borderClasses =
        variant === 'error'
            ? 'border-red-300 focus:ring-red-400 hover:border-red-400'
            : 'border-gray-300 focus:ring-blue-500 hover:border-gray-400';

    const portalDropdown =
        isOpen && menuPos
            ? createPortal(
                  <div
                      ref={menuRef}
                      style={{
                          position: 'fixed',
                          top: menuPos.top,
                          bottom: menuPos.bottom,
                          left: menuPos.left,
                          width: menuPos.width,
                          zIndex: 9999,
                      }}
                      className="bg-white border border-gray-200 rounded-xl shadow-xl overflow-hidden flex flex-col text-xs"
                  >
                      {/* Search input */}
                      <div className="p-2 border-b border-gray-100 bg-gray-50 flex items-center gap-1.5">
                          <svg
                              className="w-3.5 h-3.5 text-gray-400 shrink-0"
                              fill="none"
                              viewBox="0 0 24 24"
                              stroke="currentColor"
                          >
                              <path
                                  strokeLinecap="round"
                                  strokeLinejoin="round"
                                  strokeWidth="2"
                                  d="M21 21l-4.35-4.35m1.85-5.15a7 7 0 11-14 0 7 7 0 0114 0z"
                              />
                          </svg>
                          <input
                              ref={searchInputRef}
                              type="text"
                              value={query}
                              onChange={(e) => {
                                  setQuery(e.target.value);
                                  setHighlightedIdx(0);
                              }}
                              onKeyDown={handleSearchKeyDown}
                              placeholder={searchPlaceholder}
                              className="w-full bg-transparent text-gray-900 placeholder-gray-400 focus:outline-none text-xs py-0.5"
                          />
                          {query && (
                              <button
                                  type="button"
                                  onClick={() => {
                                      setQuery('');
                                      setHighlightedIdx(0);
                                      searchInputRef.current?.focus();
                                  }}
                                  className="text-gray-400 hover:text-gray-700 px-1 font-bold"
                                  title="Clear search"
                              >
                                  ×
                              </button>
                          )}
                      </div>

                      {/* Suggested best match shortcut */}
                      {!query.trim() && recommendedMatch && (
                          <button
                              type="button"
                              onClick={() => handleSelect(recommendedMatch.value)}
                              className="w-full px-3 py-2 text-left bg-emerald-50 hover:bg-emerald-100 border-b border-emerald-100 flex items-center justify-between gap-2 transition-colors"
                          >
                              <span className="font-bold text-emerald-900 truncate">
                                  ★ Closest match: {recommendedMatch.value}
                              </span>
                              <span className="px-1.5 py-0.5 rounded bg-emerald-200/80 text-emerald-900 font-bold text-[10px] shrink-0">
                                  {Math.round(recommendedMatch.score * 100)}%
                              </span>
                          </button>
                      )}

                      {/* Clear option */}
                      {allowClear && !query.trim() && (
                          <button
                              type="button"
                              onClick={() => handleSelect(clearValue)}
                              className="w-full px-3 py-2 text-left text-amber-800 bg-amber-50/50 hover:bg-amber-50 border-b border-gray-100 font-semibold transition-colors"
                          >
                              {clearLabel}
                          </button>
                      )}

                      {/* Scrollable options list */}
                      <div
                          style={{ maxHeight: menuPos.maxHeight }}
                          className="overflow-y-auto divide-y divide-gray-50"
                      >
                          {filteredOptions.length > 0 ? (
                              filteredOptions.map((opt, idx) => {
                                  const isSelected = value === opt.value;
                                  const isActive = idx === highlightedIdx;
                                  const isRec =
                                      recommendedMatch &&
                                      opt.value.toLowerCase() ===
                                          recommendedMatch.value.toLowerCase();
                                  return (
                                      <button
                                          key={`${opt.source || 'opt'}-${opt.value}-${opt.badge || ''}-${idx}`}
                                          type="button"
                                          onMouseEnter={() => setHighlightedIdx(idx)}
                                          onClick={() => handleSelect(opt.value)}
                                          className={`w-full px-3 py-2 text-left flex items-center justify-between gap-2 transition-colors ${
                                              isSelected
                                                  ? 'bg-blue-50 text-blue-900 font-bold'
                                                  : isActive
                                                  ? 'bg-gray-100 text-gray-900'
                                                  : 'text-gray-800 hover:bg-gray-50'
                                          }`}
                                      >
                                          <span className="truncate font-medium">
                                              {opt.label}
                                          </span>
                                          <span className="flex items-center gap-1 shrink-0">
                                              {isRec && (
                                                  <span className="px-1.5 py-0.5 rounded bg-emerald-100 text-emerald-800 font-bold text-[10px]">
                                                      Best
                                                  </span>
                                              )}
                                              {opt.badge && (
                                                  <span
                                                      className={`px-1.5 py-0.5 rounded text-[10px] font-semibold ${
                                                          opt.source === 'file'
                                                              ? 'bg-blue-100 text-blue-800'
                                                              : 'bg-gray-100 text-gray-600'
                                                      }`}
                                                  >
                                                      {opt.badge}
                                                  </span>
                                              )}
                                          </span>
                                      </button>
                                  );
                              })
                          ) : (
                              <div className="px-3 py-4 text-center text-gray-400 italic">
                                  {emptyText}
                              </div>
                          )}
                      </div>
                  </div>,
                  document.body
              )
            : null;

    return (
        <div className={`relative inline-block w-full ${className}`}>
            <button
                ref={triggerRef}
                type="button"
                disabled={disabled}
                onClick={() => {
                    if (!disabled) {
                        setIsOpen((prev) => !prev);
                    }
                }}
                className={`w-full px-2.5 py-1.5 bg-white border rounded-lg text-xs font-medium text-left flex items-center justify-between gap-2 focus:outline-none focus:ring-2 transition-colors disabled:bg-gray-100 disabled:text-gray-400 ${borderClasses}`}
            >
                <span className={`truncate ${isPlaceholder ? 'text-gray-500' : 'text-gray-900'}`}>
                    {displayLabel}
                </span>
                <svg
                    className={`w-3.5 h-3.5 text-gray-400 shrink-0 transition-transform ${
                        isOpen ? 'rotate-180' : ''
                    }`}
                    fill="none"
                    viewBox="0 0 24 24"
                    stroke="currentColor"
                >
                    <path
                        strokeLinecap="round"
                        strokeLinejoin="round"
                        strokeWidth="2"
                        d="M19 9l-7 7-7-7"
                    />
                </svg>
            </button>
            {portalDropdown}
        </div>
    );
};
