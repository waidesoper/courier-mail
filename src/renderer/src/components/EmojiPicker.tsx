import { useCallback, useEffect, useMemo, useRef, useState } from 'react'
import { Icon } from './Icons'

/** An emoji and the words people might search for it by. */
type Entry = [string, string]

type Group = { name: string; icon: string; entries: Entry[] }

// A hand-picked line-up that covers everyday mail rather than the whole Unicode set, so nothing
// has to be downloaded and the picker opens instantly.
const GROUPS: Group[] = [
  {
    name: 'Smileys',
    icon: '😀',
    entries: [
      ['😀', 'grinning happy smile'],
      ['😃', 'smiley happy smile'],
      ['😄', 'grin happy smile'],
      ['😁', 'beaming grin happy'],
      ['😆', 'laughing happy'],
      ['😅', 'sweat smile nervous'],
      ['🤣', 'rofl rolling laughing'],
      ['😂', 'joy tears laughing'],
      ['🙂', 'slight smile happy'],
      ['🙃', 'upside down smile'],
      ['😉', 'wink'],
      ['😊', 'blush smile happy'],
      ['😇', 'halo innocent angel'],
      ['🥰', 'love hearts adore'],
      ['😍', 'heart eyes love'],
      ['😘', 'kiss love'],
      ['😋', 'yum tasty'],
      ['😜', 'wink tongue playful'],
      ['🤪', 'crazy zany'],
      ['🤗', 'hug embrace'],
      ['🤭', 'oops hand over mouth'],
      ['🤔', 'thinking hmm'],
      ['🤐', 'zip mouth secret'],
      ['😐', 'neutral'],
      ['😑', 'expressionless'],
      ['😏', 'smirk'],
      ['😒', 'unamused'],
      ['🙄', 'eye roll'],
      ['😬', 'grimace awkward'],
      ['😮', 'surprised oh'],
      ['😯', 'hushed'],
      ['😲', 'astonished'],
      ['😴', 'sleeping zzz'],
      ['😪', 'sleepy'],
      ['😢', 'cry sad'],
      ['😭', 'sob crying sad'],
      ['😤', 'triumph steam huff'],
      ['😡', 'rage angry'],
      ['🤬', 'cursing swearing angry'],
      ['😱', 'scream fear shock'],
      ['😳', 'flushed embarrassed'],
      ['🥺', 'pleading puppy eyes'],
      ['😎', 'cool sunglasses'],
      ['🤓', 'nerd glasses'],
      ['🧐', 'monocle inspect'],
      ['🤒', 'sick thermometer'],
      ['🤕', 'hurt bandage'],
      ['🤢', 'nauseated sick'],
      ['🤮', 'vomit sick'],
      ['🤧', 'sneeze'],
      ['🥵', 'hot heat'],
      ['🥶', 'cold freezing'],
      ['😵', 'dizzy'],
      ['🤯', 'mind blown wow'],
      ['🤠', 'cowboy'],
      ['🥳', 'party celebrate'],
      ['🤖', 'robot'],
      ['👻', 'ghost'],
      ['💀', 'skull dead'],
      ['👽', 'alien'],
      ['🤡', 'clown'],
      ['💩', 'poop'],
      ['🙈', 'see no evil monkey'],
      ['🙉', 'hear no evil monkey'],
      ['🙊', 'speak no evil monkey']
    ]
  },
  {
    name: 'People',
    icon: '👋',
    entries: [
      ['👋', 'wave hello bye hi'],
      ['🤚', 'raised back of hand'],
      ['✋', 'raised hand stop'],
      ['🖖', 'vulcan salute'],
      ['👌', 'ok perfect'],
      ['🤌', 'pinched fingers'],
      ['✌️', 'peace victory'],
      ['🤞', 'fingers crossed luck'],
      ['🤟', 'love you gesture'],
      ['🤘', 'rock on'],
      ['👈', 'point left'],
      ['👉', 'point right'],
      ['👆', 'point up'],
      ['👇', 'point down'],
      ['👍', 'thumbs up yes like'],
      ['👎', 'thumbs down no dislike'],
      ['✊', 'fist power'],
      ['👊', 'punch fist bump'],
      ['🙌', 'raised hands celebrate'],
      ['👏', 'clap applause well done'],
      ['🙏', 'thanks please pray'],
      ['💪', 'strong muscle'],
      ['🫶', 'heart hands love'],
      ['🤝', 'handshake deal'],
      ['✍️', 'writing note'],
      ['🙋', 'raising hand'],
      ['🙆', 'ok gesture'],
      ['🙅', 'no gesture stop'],
      ['🤷', 'shrug dunno'],
      ['🤦', 'facepalm'],
      ['💁', 'information desk'],
      ['👤', 'person bust'],
      ['👥', 'people group'],
      ['🧑‍💻', 'technologist developer'],
      ['🧠', 'brain smart'],
      ['👀', 'eyes look watch']
    ]
  },
  {
    name: 'Nature',
    icon: '🌿',
    entries: [
      ['🐶', 'dog puppy'],
      ['🐱', 'cat kitten'],
      ['🐭', 'mouse'],
      ['🐹', 'hamster'],
      ['🐰', 'rabbit bunny'],
      ['🦊', 'fox'],
      ['🐻', 'bear'],
      ['🐼', 'panda'],
      ['🐨', 'koala'],
      ['🐯', 'tiger'],
      ['🦁', 'lion'],
      ['🐮', 'cow'],
      ['🐷', 'pig'],
      ['🐸', 'frog'],
      ['🐵', 'monkey'],
      ['🐔', 'chicken'],
      ['🐧', 'penguin'],
      ['🐦', 'bird'],
      ['🦅', 'eagle'],
      ['🦉', 'owl'],
      ['🐝', 'bee'],
      ['🦋', 'butterfly'],
      ['🐌', 'snail'],
      ['🐢', 'turtle'],
      ['🐍', 'snake'],
      ['🐙', 'octopus'],
      ['🦈', 'shark'],
      ['🐬', 'dolphin'],
      ['🐳', 'whale'],
      ['🌵', 'cactus'],
      ['🌲', 'tree pine'],
      ['🌳', 'tree'],
      ['🌴', 'palm tree'],
      ['🌱', 'seedling sprout'],
      ['🌿', 'herb leaf'],
      ['🍀', 'clover luck'],
      ['🌸', 'blossom flower'],
      ['🌷', 'tulip flower'],
      ['🌻', 'sunflower'],
      ['🌹', 'rose flower'],
      ['🍁', 'maple leaf autumn'],
      ['☀️', 'sun sunny'],
      ['⛅', 'partly cloudy'],
      ['🌧', 'rain'],
      ['⛈', 'storm thunder'],
      ['❄️', 'snowflake snow cold'],
      ['🔥', 'fire hot lit'],
      ['🌈', 'rainbow'],
      ['⭐', 'star'],
      ['🌙', 'moon night'],
      ['💧', 'water drop']
    ]
  },
  {
    name: 'Food',
    icon: '🍔',
    entries: [
      ['🍎', 'apple'],
      ['🍐', 'pear'],
      ['🍊', 'orange tangerine'],
      ['🍋', 'lemon'],
      ['🍌', 'banana'],
      ['🍉', 'watermelon'],
      ['🍇', 'grapes'],
      ['🍓', 'strawberry'],
      ['🍒', 'cherries'],
      ['🍑', 'peach'],
      ['🥭', 'mango'],
      ['🍍', 'pineapple'],
      ['🥝', 'kiwi'],
      ['🍅', 'tomato'],
      ['🥑', 'avocado'],
      ['🥦', 'broccoli'],
      ['🥕', 'carrot'],
      ['🌽', 'corn'],
      ['🥔', 'potato'],
      ['🍞', 'bread'],
      ['🥐', 'croissant'],
      ['🧀', 'cheese'],
      ['🥚', 'egg'],
      ['🍳', 'fried egg breakfast'],
      ['🥓', 'bacon'],
      ['🍔', 'burger hamburger'],
      ['🍟', 'fries chips'],
      ['🍕', 'pizza'],
      ['🌮', 'taco'],
      ['🥗', 'salad healthy'],
      ['🍝', 'pasta spaghetti'],
      ['🍜', 'noodles ramen'],
      ['🍣', 'sushi'],
      ['🍦', 'ice cream'],
      ['🍩', 'donut doughnut'],
      ['🍪', 'cookie biscuit'],
      ['🎂', 'birthday cake'],
      ['🍰', 'cake slice'],
      ['🍫', 'chocolate'],
      ['🍿', 'popcorn'],
      ['☕', 'coffee tea hot drink'],
      ['🍵', 'tea green'],
      ['🍺', 'beer'],
      ['🍷', 'wine'],
      ['🥂', 'champagne cheers toast'],
      ['🥤', 'soda drink cup']
    ]
  },
  {
    name: 'Activity',
    icon: '⚽',
    entries: [
      ['⚽', 'soccer football ball'],
      ['🏀', 'basketball'],
      ['🏈', 'football american'],
      ['⚾', 'baseball'],
      ['🎾', 'tennis'],
      ['🏐', 'volleyball'],
      ['🎱', 'pool billiards'],
      ['🏓', 'ping pong table tennis'],
      ['🏸', 'badminton'],
      ['🥊', 'boxing glove'],
      ['⛳', 'golf'],
      ['🏆', 'trophy win'],
      ['🥇', 'gold medal first'],
      ['🎯', 'target bullseye'],
      ['🎲', 'dice game'],
      ['🎮', 'game controller gaming'],
      ['🎧', 'headphones music'],
      ['🎸', 'guitar music'],
      ['🎹', 'piano music'],
      ['🎺', 'trumpet'],
      ['🎻', 'violin'],
      ['🥁', 'drums'],
      ['🎤', 'microphone sing'],
      ['🎬', 'clapper movie'],
      ['🎨', 'art palette paint'],
      ['🎁', 'gift present'],
      ['🎈', 'balloon party'],
      ['🎉', 'party popper celebrate'],
      ['🎊', 'confetti celebrate']
    ]
  },
  {
    name: 'Travel',
    icon: '✈️',
    entries: [
      ['🚗', 'car drive'],
      ['🚕', 'taxi cab'],
      ['🚌', 'bus'],
      ['🚲', 'bicycle bike'],
      ['🏍', 'motorcycle'],
      ['🚆', 'train'],
      ['🚇', 'subway metro'],
      ['✈️', 'airplane flight travel'],
      ['🚀', 'rocket launch'],
      ['🚁', 'helicopter'],
      ['⛵', 'sailboat'],
      ['🚢', 'ship'],
      ['🗺', 'map world'],
      ['🧭', 'compass direction'],
      ['🏔', 'mountain'],
      ['🏖', 'beach holiday'],
      ['🏕', 'camping tent'],
      ['🏠', 'house home'],
      ['🏢', 'office building work'],
      ['🗽', 'statue of liberty'],
      ['🗼', 'tokyo tower'],
      ['🏰', 'castle'],
      ['🎡', 'ferris wheel'],
      ['🌉', 'bridge night']
    ]
  },
  {
    name: 'Objects',
    icon: '💡',
    entries: [
      ['💡', 'bulb idea light'],
      ['🔌', 'plug power'],
      ['🔋', 'battery'],
      ['💻', 'laptop computer'],
      ['🖥', 'desktop monitor'],
      ['⌨️', 'keyboard'],
      ['🖨', 'printer'],
      ['📱', 'phone mobile'],
      ['☎️', 'telephone'],
      ['📞', 'phone receiver call'],
      ['📧', 'email e-mail'],
      ['📨', 'incoming mail envelope'],
      ['📩', 'envelope mail'],
      ['📎', 'paperclip attach'],
      ['📌', 'pin pushpin'],
      ['📍', 'location pin'],
      ['📁', 'folder'],
      ['📂', 'open folder'],
      ['📅', 'calendar date'],
      ['📊', 'chart bar report'],
      ['📈', 'chart up growth'],
      ['📉', 'chart down loss'],
      ['📋', 'clipboard list'],
      ['📝', 'memo note write'],
      ['✏️', 'pencil edit'],
      ['📖', 'book read'],
      ['📚', 'books study'],
      ['📰', 'newspaper news'],
      ['🔒', 'lock secure private'],
      ['🔓', 'unlock'],
      ['🔑', 'key'],
      ['🔍', 'search magnifier'],
      ['🔔', 'bell notification'],
      ['⏰', 'alarm clock time'],
      ['⏳', 'hourglass waiting'],
      ['📷', 'camera photo'],
      ['💰', 'money bag cash'],
      ['💳', 'card credit payment'],
      ['💵', 'dollar money cash'],
      ['🧾', 'receipt invoice'],
      ['🔧', 'wrench tool fix'],
      ['🔨', 'hammer'],
      ['🛠', 'tools repair'],
      ['🧪', 'test tube science'],
      ['🧲', 'magnet'],
      ['💊', 'pill medicine'],
      ['🏷', 'label tag'],
      ['✂️', 'scissors cut'],
      ['🗑', 'trash bin delete'],
      ['🔦', 'flashlight']
    ]
  },
  {
    name: 'Symbols',
    icon: '❤️',
    entries: [
      ['❤️', 'heart love red'],
      ['🧡', 'orange heart'],
      ['💛', 'yellow heart'],
      ['💚', 'green heart'],
      ['💙', 'blue heart'],
      ['💜', 'purple heart'],
      ['🖤', 'black heart'],
      ['🤍', 'white heart'],
      ['💔', 'broken heart'],
      ['💯', 'hundred perfect'],
      ['✅', 'check done yes'],
      ['✔️', 'check mark tick'],
      ['❌', 'x cross no'],
      ['❗', 'exclamation important'],
      ['❓', 'question help'],
      ['⚠️', 'warning caution'],
      ['⛔', 'no entry stop'],
      ['🚫', 'prohibited forbidden'],
      ['♻️', 'recycle'],
      ['🔴', 'red circle'],
      ['🟠', 'orange circle'],
      ['🟡', 'yellow circle'],
      ['🟢', 'green circle'],
      ['🔵', 'blue circle'],
      ['🟣', 'purple circle'],
      ['⚫', 'black circle'],
      ['⚪', 'white circle'],
      ['➡️', 'right arrow next'],
      ['⬅️', 'left arrow back'],
      ['⬆️', 'up arrow'],
      ['⬇️', 'down arrow'],
      ['🔁', 'repeat loop'],
      ['➕', 'plus add'],
      ['➖', 'minus remove'],
      ['✨', 'sparkles new shine'],
      ['💤', 'sleep zzz'],
      ['🆗', 'ok button'],
      ['🆕', 'new button'],
      ['⚡', 'zap lightning fast'],
      ['✳️', 'asterisk']
    ]
  }
]

export function EmojiPicker({
  onRemember,
  onPick
}: {
  /** Called before focus leaves the body, so the picker can put the caret back. */
  onRemember: () => void
  onPick: (emoji: string) => void
}) {
  const [open, setOpen] = useState(false)
  const [query, setQuery] = useState('')
  const [group, setGroup] = useState(0)
  /** Viewport coordinates for the menu, so it can never be clipped by the composer. */
  const [pos, setPos] = useState<{ top: number; left: number; width: number } | null>(null)
  const wrap = useRef<HTMLDivElement>(null)
  const menu = useRef<HTMLDivElement>(null)
  const trigger = useRef<HTMLButtonElement>(null)

  const place = useCallback(() => {
    const button = trigger.current?.getBoundingClientRect()
    if (!button) return null
    const width = Math.min(312, window.innerWidth - 16)
    const left = Math.min(Math.max(8, button.right - width), window.innerWidth - width - 8)
    const below = button.bottom + 6
    // Roughly the menu's height; flip above the toolbar when it would run off the bottom.
    const top = below + 310 <= window.innerHeight - 8 ? below : Math.max(8, button.top - 316)
    return { top, left, width }
  }, [])

  useEffect(() => {
    if (!open) return
    const update = () => setPos(place())
    update()
    window.addEventListener('resize', update)
    window.addEventListener('scroll', update, true)
    return () => {
      window.removeEventListener('resize', update)
      window.removeEventListener('scroll', update, true)
    }
  }, [open, place])

  useEffect(() => {
    if (!open) return
    const dismiss = (event: MouseEvent) => {
      const target = event.target as Node
      if (wrap.current?.contains(target) || menu.current?.contains(target)) return
      setOpen(false)
    }
    document.addEventListener('mousedown', dismiss)
    return () => document.removeEventListener('mousedown', dismiss)
  }, [open])

  const search = query.trim().toLowerCase()
  const shown = useMemo(() => {
    if (search) {
      return GROUPS.flatMap((item) =>
        item.entries.filter(([, words]) => words.includes(search))
      )
    }
    return GROUPS[group].entries
  }, [search, group])

  const toggle = () => {
    if (open) {
      setOpen(false)
      return
    }
    setQuery('')
    // Measured before opening so the first paint is already in place.
    setPos(place())
    setOpen(true)
  }

  return (
    <div className="emoji-wrap" ref={wrap}>
      <button
        ref={trigger}
        type="button"
        className="icon-btn"
        title="Insert emoji"
        aria-label="Insert emoji"
        aria-expanded={open}
        onMouseDown={onRemember}
        onClick={toggle}
      >
        <Icon name="smile" size={15} />
      </button>
      {open && pos ? (
        <div
          ref={menu}
          className="quick-menu emoji-menu"
          style={{ position: 'fixed', top: pos.top, left: pos.left, right: 'auto', width: pos.width }}
          onKeyDown={(event) => {
            if (event.key !== 'Escape') return
            // The composer closes itself on Escape; while the picker is open Escape only closes it.
            event.preventDefault()
            event.stopPropagation()
            setOpen(false)
          }}
        >
          <div className="emoji-search">
            <Icon name="search" size={13} />
            <input
              className="quick-field"
              type="text"
              placeholder="Search emoji"
              aria-label="Search emoji"
              value={query}
              onChange={(event) => setQuery(event.target.value)}
              autoFocus
            />
          </div>
          {search ? null : (
            <div className="emoji-tabs" role="tablist" aria-label="Emoji categories">
              {GROUPS.map((item, index) => (
                <button
                  key={item.name}
                  type="button"
                  role="tab"
                  aria-selected={index === group}
                  aria-label={item.name}
                  title={item.name}
                  className={`emoji-tab ${index === group ? 'active' : ''}`}
                  onClick={() => setGroup(index)}
                >
                  {item.icon}
                </button>
              ))}
            </div>
          )}
          {shown.length ? (
            <div className="emoji-grid" role="group" aria-label={search ? 'Search results' : GROUPS[group].name}>
              {shown.map(([emoji, words]) => (
                <button
                  key={`${emoji}-${words}`}
                  type="button"
                  className="emoji-btn"
                  title={words.replace(/\s+/g, ' ')}
                  aria-label={words}
                  onClick={() => onPick(emoji)}
                >
                  {emoji}
                </button>
              ))}
            </div>
          ) : (
            <div className="emoji-empty">No emoji match “{query.trim()}”.</div>
          )}
        </div>
      ) : null}
    </div>
  )
}
