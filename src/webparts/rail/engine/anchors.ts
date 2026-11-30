/**
 * The rail is drawn over the whole page but lives in its own web part, so the other web parts tell it
 * where things are by tagging elements with these attributes.
 *
 *   data-nta-rail="hero"        the hero block (its bottom edge is where the route starts)
 *   data-nta-rail="side"        the framing-story card (the route starts below it)
 *   data-nta-rail="work-wrap"   the centred content wrapper of the tasks section (sets the route's left/right margins)
 *   data-nta-rail="map"         the journey-map section (the horizontal run is drawn near its top)
 *   data-nta-rail="map-box"     the map card (its bottom edge ends the first vertical stretch)
 *   data-nta-rail="soon-end"    the strip of upcoming tasks (its bottom edge ends the last vertical stretch)
 *   data-nta-rail="sun"         the SVG sun in the footer (the route ends at its left edge)
 *
 *   data-nta-rail-station="map" | "tasks" | "soon"   the three section headings that get a station on the route
 */
export const ANCHOR_ATTR = 'data-nta-rail';
export const STATION_ATTR = 'data-nta-rail-station';

export const ANCHOR_NAMES = ['hero', 'side', 'work-wrap', 'map', 'map-box', 'soon-end', 'sun'];
export const STATION_KEYS = ['map', 'tasks', 'soon'];
