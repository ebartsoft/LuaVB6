-- breakout.lua
-- Lua 5.4.8 VB6 DLL demo game.
--
-- The game, its sprites, collision logic and sound data are generated here.
-- VB6 only provides the canvas, keyboard, timing and WAV playback through
-- the vb_* host functions registered by modDemo.

local W, H = vb_width(), vb_height()

local function rgb(r, g, b)
  return r + g * 256 + b * 65536
end

local COL = {
  bg     = rgb(12, 12, 24),
  wall   = rgb(50, 50, 70),
  paddle = rgb(80, 200, 255),
  ball   = rgb(255, 255, 255),
  text   = rgb(230, 230, 240),
  bricks = {
    rgb(255, 80, 80), rgb(255, 160, 60), rgb(255, 230, 70),
    rgb(90, 220, 120), rgb(90, 170, 255),
  },
}

------------------------------------------------------------------ sounds ------
-- Lua generates PCM WAV files; VB6 plays them asynchronously.
local snd = {}

-- Some audio stacks drop very short WAVs. Keep each generated tone exactly as
-- written and append a silent tail so the clip lasts at least this long.
local SFX_MIN_SECONDS = 0.25

local function make_wav(path, dur, fn)
  local rate = 22050
  local n = math.floor(rate * dur)
  local parts = {}
  for i = 0, n - 1 do
    local t = i / rate
    local v = fn(t, dur)
    if v > 1 then v = 1 elseif v < -1 then v = -1 end
    parts[i + 1] = string.pack('<i2', math.floor(v * 12000))
  end
  local pcm = table.concat(parts)
  local min_bytes = math.ceil(rate * SFX_MIN_SECONDS) * 2
  if #pcm < min_bytes then
    pcm = pcm .. string.rep('\0', min_bytes - #pcm)
  end
  local hdr = 'RIFF' .. string.pack('<I4', 36 + #pcm) ..
              'WAVEfmt ' ..
              string.pack('<I4I2I2I4I4I2I2', 16, 1, 1, rate, rate * 2, 2, 16) ..
              'data' .. string.pack('<I4', #pcm)
  local f = assert(io.open(path, 'wb'))
  f:write(hdr, pcm)
  f:close()
  return path
end

local function gen_sounds()
  local ok, err = pcall(function()
    local dir = vb_appdir() .. '\\'
    snd.paddle = make_wav(dir .. 'lua_paddle.wav', 0.06, function(t)
      return (math.sin(2 * math.pi * 440 * t) >= 0) and 0.35 or -0.35
    end)
    snd.brick = make_wav(dir .. 'lua_brick.wav', 0.05, function(t, dur)
      local f = 880 + 500 * (t / dur)
      return (math.sin(2 * math.pi * f * t) >= 0) and 0.4 or -0.4
    end)
    snd.lose = make_wav(dir .. 'lua_lose.wav', 0.35, function(t, dur)
      local f = 240 - 120 * (t / dur)
      return math.sin(2 * math.pi * f * t) * 0.4
    end)
    snd.win = make_wav(dir .. 'lua_win.wav', 0.45, function(t, dur)
      local f = 440 + 880 * (t / dur)
      return math.sin(2 * math.pi * f * t) * 0.4
    end)
  end)
  if not ok then
    vb_log('sound generation skipped: ' .. tostring(err))
    snd = {}
  end
end

local function play(name)
  local p = snd[name]
  if p then vb_play(p) end
end

------------------------------------------------------------------ game --------
local Game = {}
Game.__index = Game

function Game.new()
  local self = setmetatable({}, Game)
  self.pw, self.ph = 74, 10
  self.px = (W - self.pw) / 2
  self.py = H - 28
  self.score = 0
  self.lives = 3
  self.state = 'play'
  self.particles = {}
  self.bricks = {}

  local cols, rows = 9, 5
  local bw, bh, gap = 50, 16, 4
  local left = (W - (cols * (bw + gap) - gap)) / 2
  for r = 1, rows do
    self.bricks[r] = {}
    for c = 1, cols do
      self.bricks[r][c] = {
        x = left + (c - 1) * (bw + gap),
        y = 50 + (r - 1) * (bh + gap),
        w = bw, h = bh, alive = true,
        col = COL.bricks[((r - 1) % #COL.bricks) + 1],
      }
    end
  end
  self:reset_ball()
  return self
end

function Game:reset_ball()
  self.bx, self.by, self.br = W / 2, H / 2, 6
  local a = math.random() * 0.8 - 0.4
  self.vx = math.sin(a) * 220
  self.vy = -math.cos(a) * 220
end

function Game:reset_game()
  self.score, self.lives, self.state = 0, 3, 'play'
  for r = 1, #self.bricks do
    for c = 1, #self.bricks[r] do
      self.bricks[r][c].alive = true
    end
  end
  self.particles = {}
  self:reset_ball()
end

function Game:hit_brick()
  for r = 1, #self.bricks do
    local row = self.bricks[r]
    for c = 1, #row do
      local b = row[c]
      if b.alive then
        local cx = math.max(b.x, math.min(self.bx, b.x + b.w))
        local cy = math.max(b.y, math.min(self.by, b.y + b.h))
        local dx, dy = self.bx - cx, self.by - cy
        if dx * dx + dy * dy <= self.br * self.br then
          b.alive = false
          self.score = self.score + 10 * (6 - r)
          self.vy = -self.vy
          play('brick')
          for i = 1, 8 do
            self.particles[#self.particles + 1] = {
              x = b.x + b.w / 2, y = b.y + b.h / 2,
              vx = (math.random() - 0.5) * 180,
              vy = (math.random() - 0.5) * 180,
              life = 0.45, col = b.col,
            }
          end
          return
        end
      end
    end
  end
end

function Game:bricks_left()
  local n = 0
  for r = 1, #self.bricks do
    for c = 1, #self.bricks[r] do
      if self.bricks[r][c].alive then n = n + 1 end
    end
  end
  return n
end

function Game:update(dt)
  if self.state ~= 'play' then
    if vb_key(32) then
      if self.state == 'lose' then
        self:reset_game()
      elseif self.state == 'win' then
        self.state = 'done'
      end
    end
  else
    if vb_key(37) then self.px = math.max(0, self.px - 330 * dt) end
    if vb_key(39) then self.px = math.min(W - self.pw, self.px + 330 * dt) end

    self.bx = self.bx + self.vx * dt
    self.by = self.by + self.vy * dt

    if self.bx < self.br then
      self.bx = self.br
      self.vx = math.abs(self.vx)
    elseif self.bx > W - self.br then
      self.bx = W - self.br
      self.vx = -math.abs(self.vx)
    end
    if self.by < self.br then
      self.by = self.br
      self.vy = math.abs(self.vy)
    end

    if self.by > H + 20 then
      self.lives = self.lives - 1
      if self.lives <= 0 then
        self.state = 'lose'
        play('lose')
      else
        self:reset_ball()
      end
    end

    if self.vy > 0 and self.by + self.br >= self.py and
       self.by - self.br <= self.py + self.ph and
       self.bx >= self.px - self.br and
       self.bx <= self.px + self.pw + self.br then
      self.by = self.py - self.br
      self.vy = -math.abs(self.vy)
      local rel = (self.bx - (self.px + self.pw / 2)) / (self.pw / 2)
      self.vx = rel * 280
      play('paddle')
    end

    self:hit_brick()
    if self:bricks_left() == 0 then
      self.state = 'win'
      play('win')
    end
  end

  for i = #self.particles, 1, -1 do
    local p = self.particles[i]
    p.x = p.x + p.vx * dt
    p.y = p.y + p.vy * dt
    p.vy = p.vy + 240 * dt
    p.life = p.life - dt
    if p.life <= 0 then table.remove(self.particles, i) end
  end
end

function Game:draw()
  vb_clear(COL.bg)
  vb_rect(0, 0, W, H, COL.wall)

  for r = 1, #self.bricks do
    for c = 1, #self.bricks[r] do
      local b = self.bricks[r][c]
      if b.alive then
        vb_fillrect(b.x, b.y, b.w, b.h, b.col)
        vb_rect(b.x, b.y, b.w, b.h, rgb(20, 20, 30))
      end
    end
  end

  for i = 1, #self.particles do
    local p = self.particles[i]
    vb_fillrect(p.x, p.y, 3, 3, p.col)
  end

  vb_fillrect(self.px, self.py, self.pw, self.ph, COL.paddle)
  vb_fillrect(self.bx - self.br, self.by - self.br,
              self.br * 2, self.br * 2, COL.ball)
  vb_text(10, 10, string.format('SCORE %d   LIVES %d', self.score, self.lives), COL.text)

  if self.state == 'lose' then
    vb_text(W / 2 - 100, H / 2 - 10, 'GAME OVER - SPACE', COL.text)
  elseif self.state == 'win' then
    vb_text(W / 2 - 90, H / 2 - 10, 'YOU WIN - SPACE', COL.text)
  end
end

function Game:run()
  gen_sounds()
  math.randomseed(os.time())
  local last = vb_time()
  while not vb_quit() do
    local now = vb_time()
    local dt = (now - last) / 1000
    last = now
    if dt < 0 then dt = 0 elseif dt > 0.05 then dt = 0.05 end

    self:update(dt)
    self:draw()
    if self.state == 'done' then break end
    if not vb_frame() then break end
  end
  return string.format('final score %d', self.score)
end

local game = Game.new()
return game:run()
