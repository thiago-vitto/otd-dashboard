(function(){
  var svg = document.querySelector('.volume-svg');
  if(!svg) return;
  var tooltip = document.getElementById('vol-tooltip');
  var tDate = document.getElementById('vol-tooltip-date');
  var tValue = document.getElementById('vol-tooltip-value');
  var crosshair = document.getElementById('vol-crosshair');
  var points = Array.prototype.slice.call(svg.querySelectorAll('.pt-hit'));
  var wrap = svg.closest('.volume-chart-wrap');

  function showAt(pt){
    var cx = pt.getAttribute('cx');
    crosshair.setAttribute('x1', cx);
    crosshair.setAttribute('x2', cx);
    crosshair.style.opacity = '1';
    tDate.textContent = pt.getAttribute('data-date');
    tValue.textContent = pt.getAttribute('data-value');
    var rect = svg.getBoundingClientRect();
    var wrapRect = wrap.getBoundingClientRect();
    var scale = rect.width / 640;
    var px = (parseFloat(cx) * scale) + (rect.left - wrapRect.left);
    var py = (parseFloat(pt.getAttribute('cy')) * scale) + (rect.top - wrapRect.top);
    tooltip.style.left = px + 'px';
    tooltip.style.top = py + 'px';
    tooltip.style.opacity = '1';
  }
  function hide(){
    crosshair.style.opacity = '0';
    tooltip.style.opacity = '0';
  }
  points.forEach(function(pt){
    pt.addEventListener('pointerenter', function(){ showAt(pt); });
    pt.addEventListener('focus', function(){ showAt(pt); });
    pt.setAttribute('tabindex', '0');
  });
  svg.addEventListener('pointerleave', hide);
  svg.addEventListener('blur', hide, true);
})();
