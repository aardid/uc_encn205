#!/bin/bash

analyze_lec() {
    local lec="$1"
    echo ""
    echo "========== $lec =========="
    
    count=$(unzip -l "$lec" 2>/dev/null | grep -c 'ppt/slides/slide[0-9]*.xml')
    echo "Slides: $count"
    
    # Slide 1 (title/outline)
    echo "--- SLIDE 1 (Title/Outline) ---"
    unzip -p "$lec" "ppt/slides/slide1.xml" 2>/dev/null | grep -o '<a:t>[^<]*</a:t>' | sed 's/<a:t>//g; s/<\/a:t>//g' | head -8 | tr '\n' ' '
    echo ""
    
    # Slide 2 (usually outline)
    echo "--- SLIDE 2 (Outline/Intro) ---"
    unzip -p "$lec" "ppt/slides/slide2.xml" 2>/dev/null | grep -o '<a:t>[^<]*</a:t>' | sed 's/<a:t>//g; s/<\/a:t>//g' | head -8 | tr '\n' ' '
    echo ""
    
    # Mid-point slide
    mid=$((count/2))
    echo "--- SLIDE $mid (Content) ---"
    unzip -p "$lec" "ppt/slides/slide${mid}.xml" 2>/dev/null | grep -o '<a:t>[^<]*</a:t>' | sed 's/<a:t>//g; s/<\/a:t>//g' | head -8 | tr '\n' ' '
    echo ""
    
    # Last few slides
    echo "--- SLIDE $count (Ending) ---"
    unzip -p "$lec" "ppt/slides/slide${count}.xml" 2>/dev/null | grep -o '<a:t>[^<]*</a:t>' | sed 's/<a:t>//g; s/<\/a:t>//g' | head -8 | tr '\n' ' '
    echo ""
}

for lec in Lecture{07,08,09,10}_*.pptx; do
    if [ -f "$lec" ]; then
        analyze_lec "$lec"
    fi
done
