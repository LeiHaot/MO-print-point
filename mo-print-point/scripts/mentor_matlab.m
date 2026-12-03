function mentor_matlab(phase, workDir)
% Calculate spectral Y in MATLAB, then draw the same values with the agreed axes.
request = jsondecode(fileread(fullfile(workDir, 'input.json'), Encoding='UTF-8'));
switch phase
    case 'process'
        for i = 1:numel(request.panels)
            preparePanel(request.panels(i), workDir, i);
        end
    case 'draw'
        layout = jsondecode(fileread(fullfile(workDir, 'layout.json'), Encoding='UTF-8'));
        assert(numel(layout.panels) == numel(request.panels), 'Inconsistent panel count.');
        assert(any(strcmpi(listfonts, 'Times New Roman')), 'Times New Roman is required.');
        for i = 1:numel(request.panels)
            record = load(fullfile(workDir, sprintf('panel-%d.mat', i)), 'state');
            drawPanel(record.state, layout.panels(i), workDir, i);
        end
    otherwise
        error('Unknown MATLAB backend phase: %s', phase);
end
end

function preparePanel(panel, folder, index)
count = numel(panel.series);
path = fullfile(folder, sprintf('input-%d.bin', index));
file = fopen(path, 'rb', 'ieee-le');
assert(file >= 0, 'Cannot open %s.', path);
closer = onCleanup(@() fclose(file));
encoded = fread(file, Inf, '*double');
clear closer
assert(~isempty(encoded) && mod(numel(encoded), count+1)==0, 'Incomplete numeric input.');
raw = reshape(encoded, count+1, []).';
assert(all(isfinite(raw(:,1))) && ~any(isinf(raw), 'all'), 'Invalid numeric input.');
data = table(raw(:,1), VariableNames={'X'});
series = panel.series;
settings = panel.smoothing;
window = settings.window;
for i = 1:count
    series(i).rawColumn = sprintf('raw_%d', i);
    data.(series(i).rawColumn) = raw(:,i+1);
    series(i).plottedColumn = series(i).rawColumn;
end
if ~isempty(window)
    assert(isscalar(window) && window == fix(window) && window >= 5 && mod(window,2)==1, ...
        'A centered quadratic Savitzky-Golay window must be odd and at least five points.');
    assert(settings.order == 2 && strcmp(settings.boundary, 'reflect'), ...
        'Expected a quadratic Savitzky-Golay filter with reflected boundaries.');
    half = (window-1)/2;
    sample = (-half:half).'/half;
    % Intercept of the least-squares local quadratic, at the central sample.
    fit = pinv([ones(window,1), sample, sample.^2]);
    weights = fit(1,:).';
    for i = 1:count
        series(i).plottedColumn = sprintf('smooth_%d', i);
        data.(series(i).plottedColumn) = smoothRuns(data.(series(i).rawColumn), weights, series(i).name);
    end
end

state = struct('data', data, 'series', series, 'smoothing', settings, ...
    'xlabel', panel.xlabel, 'ylabel', panel.ylabel, 'legend_position', panel.legend_position);
save(fullfile(folder, sprintf('panel-%d.mat', index)), 'state');
columns = [{'X'}, {series.plottedColumn}];
path = fullfile(folder, sprintf('processed-%d.bin', index));
file = fopen(path, 'wb', 'ieee-le');
assert(file >= 0, 'Cannot create %s.', path);
closer = onCleanup(@() fclose(file)); %#ok<NASGU>
elements = fwrite(file, data{:,columns}.', 'double');
assert(elements == height(data)*numel(columns), 'Incomplete numeric output.');
end

function result = smoothRuns(y, weights, name)
half = (numel(weights)-1)/2;
result = NaN(size(y));
edges = diff([false; isfinite(y); false]);
starts = find(edges == 1);
stops = find(edges == -1)-1;
for k = 1:numel(starts)
    rows = starts(k):stops(k);
    v = y(rows);
    assert(numel(v) >= numel(weights), ...
        'The window exceeds a continuous segment in %s, rows %d-%d.', name, starts(k), stops(k));
    % Origin Reflect repeats the edge sample: [b a | a b ... y z | z y].
    padded = [v(half:-1:1); v; v(end:-1:end-half+1)];
    result(rows) = conv(padded, weights, 'valid');
    assert(all(isfinite(result(rows))), 'The filter produced non-finite values in %s.', name);
end
end

function drawPanel(state, layout, folder, index)
fig = figure(Visible='off', Color='white', Units='points', ...
    Position=[100 100 720 500], PaperUnits='points', PaperPositionMode='manual', ...
    PaperPosition=[0 0 720 500], PaperSize=[720 500], NumberTitle='off', ...
    Name=sprintf('Panel %d',index));
closer = onCleanup(@() close(fig)); %#ok<NASGU>
fig.UserData = state;
frame = [.15 .19 .80 .76];
ax = axes(fig, Units='normalized', Position=frame, PositionConstraint='innerposition', ...
    FontName='Times New Roman', FontSize=18, TickDir='in', TickLength=[.009 .009], ...
    Box='on', LineWidth=1, XColor='black', YColor='black', Layer='top', TickLabelInterpreter='none');
hold(ax, 'on');
series = state.series;
lines = gobjects(1,numel(series));
for i = 1:numel(series)
    s = series(i);
    rgb = sscanf(s.color(2:end), '%2x', [1 3])/255;
    lines(i) = plot(ax, state.data.X, state.data.(s.plottedColumn), ...
        Color=rgb, LineWidth=1.6, DisplayName=s.name, Tag=sprintf('series-%d', i));
end
ax.XLim = layout.xaxis.limits; ax.YLim = layout.yaxis.limits;
ax.XTick = layout.xaxis.ticks; ax.YTick = layout.yaxis.ticks;
ax.XAxis.Exponent = 0; ax.YAxis.Exponent = 0;
ax.XTickLabel = tickLabels(layout.xaxis); ax.YTickLabel = tickLabels(layout.yaxis);
ax.XMinorTick = 'off'; ax.YMinorTick = 'off';
labelX = xlabel(ax, state.xlabel, Interpreter='none', FontName='Times New Roman', FontSize=19);
labelY = ylabel(ax, state.ylabel, Interpreter='none', FontName='Times New Roman', FontSize=19);
where = {'auto','bottom-left','bottom-right','top-left','top-right','outside'};
locations = {'best','southwest','southeast','northwest','northeast','southoutside'};
pos = find(strcmp(where, state.legend_position), 1);
assert(~isempty(pos), 'Unknown legend position: %s.', state.legend_position);
% A non-breaking space keeps each actual line sample visible in the legend.
% MATLAB copies each legend label into its source line's DisplayName. Use
% separate swatches here so the real data lines keep their series names.
blank = repmat({char(160)}, 1, numel(lines));
swatches = gobjects(size(lines));
for i = 1:numel(lines)
    swatches(i) = line(ax, NaN, NaN, Color=lines(i).Color, LineWidth=lines(i).LineWidth, ...
        LineStyle=lines(i).LineStyle, Tag=sprintf('legend-swatch-%d',i), ...
        HitTest='off', PickableParts='none');
end
lg = legend(ax, swatches, blank, Location=locations{pos}, Interpreter='none', Box='off', ...
    FontName='Times New Roman', FontSize=17, AutoUpdate='off');
if strcmp(state.legend_position, 'outside')
    lg.NumColumns = min(8, numel(series));
elseif numel(series) > 4
    lg.NumColumns = ceil(numel(series)/4);
end
drawnow;
stem = fullfile(folder, sprintf('panel-%d', index));
savefig(fig, [stem '.fig']);

% The slide supplies its own editable titles and legend. Restore the common
% frame in case a native outside legend changed the axes dimensions.
delete(lg);
delete(swatches);
labelX.Visible = 'off';
labelY.Visible = 'off';
ax.Position = frame;
drawnow;
print(fig, [stem '.svg'], '-dsvg', '-vector');
print(fig, [stem '.png'], '-dpng', '-r160');
end

function labels = tickLabels(axis)
if isfield(axis, 'labels')
    labels = string(axis.labels);
    return
end
t = axis.ticks(:);
for precision = 4:17
    labels = compose(sprintf('%%.%dg', precision), t);
    if numel(unique(labels))==numel(t) && all(abs(str2double(labels)-t)<=min(diff(t))*1e-7)
        break
    end
end
labels = replace(labels, '-', char(8722));
end
