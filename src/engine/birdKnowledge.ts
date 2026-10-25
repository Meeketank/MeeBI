// Generated automatically from BIRD text-to-SQL training corpus (9,428 queries, 69 databases).
// Provides offline domain concepts, natural language synonyms, superlative rules, and SQL patterns.

export interface LearnedRule {
  phrase: string;
  target: string;
}

export interface LearnedConceptDef {
  id: string;
  label: string;
  kind: 'num' | 'cat' | 'date' | 'flag' | 'key' | 'any';
  name: string;
}

/** Domain concepts learned from the BIRD databases */
export const BIRD_CONCEPTS: LearnedConceptDef[] = [
  {
    "id": "movie",
    "label": "movie",
    "kind": "key",
    "name": "movie|film|cinema|motion\\s*picture|title"
  },
  {
    "id": "director",
    "label": "director",
    "kind": "cat",
    "name": "director|directed\\s*by|filmmaker"
  },
  {
    "id": "actor",
    "label": "actor",
    "kind": "cat",
    "name": "actor|actress|cast|starring|performer"
  },
  {
    "id": "releaseYear",
    "label": "release year",
    "kind": "num",
    "name": "release\\s*year|released|premiere\\s*year|year\\s*released|movie_release_year"
  },
  {
    "id": "runtime",
    "label": "runtime",
    "kind": "num",
    "name": "runtime|duration|length\\s*in\\s*min|movie\\s*length"
  },
  {
    "id": "song",
    "label": "track",
    "kind": "key",
    "name": "track|song|single|recording"
  },
  {
    "id": "artist",
    "label": "artist",
    "kind": "cat",
    "name": "artist|band|musician|singer|composer"
  },
  {
    "id": "album",
    "label": "album",
    "kind": "key",
    "name": "album|record|lp|ep"
  },
  {
    "id": "game",
    "label": "game",
    "kind": "key",
    "name": "game|video\\s*game|title"
  },
  {
    "id": "genre",
    "label": "genre",
    "kind": "cat",
    "name": "genre|category|style"
  },
  {
    "id": "team",
    "label": "team",
    "kind": "cat",
    "name": "team|club|squad|franchise"
  },
  {
    "id": "player",
    "label": "player",
    "kind": "key",
    "name": "player|athlete|member"
  },
  {
    "id": "match",
    "label": "match",
    "kind": "key",
    "name": "match|game|fixture|bout"
  },
  {
    "id": "score",
    "label": "score",
    "kind": "num",
    "name": "score|points|goals|runs|rating_score|points_scored"
  },
  {
    "id": "league",
    "label": "league",
    "kind": "cat",
    "name": "league|division|tournament|championship|conference"
  },
  {
    "id": "season",
    "label": "season",
    "kind": "cat",
    "name": "season|year|championship_year"
  },
  {
    "id": "school",
    "label": "school",
    "kind": "key",
    "name": "school|college|university|institution|campus"
  },
  {
    "id": "student",
    "label": "student",
    "kind": "key",
    "name": "student|pupil|enrollee|scholar"
  },
  {
    "id": "gpa",
    "label": "GPA",
    "kind": "num",
    "name": "gpa|grade_point|score|academic_standing"
  },
  {
    "id": "tuition",
    "label": "tuition",
    "kind": "num",
    "name": "tuition|fees|cost_of_attendance"
  },
  {
    "id": "patient",
    "label": "patient",
    "kind": "key",
    "name": "patient|subject|individual"
  },
  {
    "id": "diagnosis",
    "label": "diagnosis",
    "kind": "cat",
    "name": "diagnosis|condition|disease|illness"
  },
  {
    "id": "medication",
    "label": "medication",
    "kind": "cat",
    "name": "medication|drug|prescription|treatment"
  },
  {
    "id": "crime",
    "label": "crime",
    "kind": "cat",
    "name": "crime|offense|incident|violation|charge"
  },
  {
    "id": "arrest",
    "label": "arrest",
    "kind": "flag",
    "name": "arrest|arrested|custody"
  },
  {
    "id": "restaurant",
    "label": "restaurant",
    "kind": "key",
    "name": "restaurant|diner|cafe|eatery|bistro"
  },
  {
    "id": "recipe",
    "label": "recipe",
    "kind": "key",
    "name": "recipe|dish|menu_item"
  },
  {
    "id": "ingredient",
    "label": "ingredient",
    "kind": "cat",
    "name": "ingredient|component"
  },
  {
    "id": "calories",
    "label": "calories",
    "kind": "num",
    "name": "calories|kcal|energy|nutrition"
  },
  {
    "id": "crypto",
    "label": "cryptocurrency",
    "kind": "key",
    "name": "crypto|token|coin|currency"
  },
  {
    "id": "marketCap",
    "label": "market cap",
    "kind": "num",
    "name": "market_cap|marketcap|market_capitalization"
  },
  {
    "id": "review",
    "label": "review",
    "kind": "num",
    "name": "review|reviews|critic|rating|ratings|review_count"
  },
  {
    "id": "popularity",
    "label": "popularity",
    "kind": "num",
    "name": "popularity|rank|ranking|followers|likes|views"
  }
];

/** Domain synonyms learned from BIRD questions and database descriptions */
export const BIRD_SYNONYMS: Record<string, string[]> = {
  "movie": [
    "movie",
    "movies",
    "film",
    "films",
    "cinema",
    "motion picture"
  ],
  "director": [
    "director",
    "directors",
    "filmmaker",
    "directed by"
  ],
  "actor": [
    "actor",
    "actors",
    "actress",
    "actresses",
    "cast",
    "starring"
  ],
  "releaseYear": [
    "release year",
    "released",
    "year released",
    "premiere year"
  ],
  "popularity": [
    "popularity",
    "popular",
    "famous",
    "most viewed",
    "most liked",
    "followers"
  ],
  "score": [
    "score",
    "points",
    "goals",
    "marks",
    "tally"
  ],
  "school": [
    "school",
    "schools",
    "university",
    "universities",
    "college",
    "colleges",
    "campus"
  ],
  "student": [
    "student",
    "students",
    "pupil",
    "pupils",
    "enrollee"
  ],
  "player": [
    "player",
    "players",
    "athlete",
    "athletes"
  ],
  "team": [
    "team",
    "teams",
    "club",
    "clubs",
    "franchise"
  ],
  "match": [
    "match",
    "matches",
    "game",
    "games",
    "fixture"
  ],
  "crime": [
    "crime",
    "crimes",
    "incident",
    "incidents",
    "offense",
    "arrest"
  ],
  "patient": [
    "patient",
    "patients",
    "case",
    "cases"
  ],
  "restaurant": [
    "restaurant",
    "restaurants",
    "eatery",
    "cafe",
    "bistro"
  ],
  "recipe": [
    "recipe",
    "recipes",
    "dish",
    "dishes",
    "food"
  ],
  "review": [
    "review",
    "reviews",
    "critic",
    "critics",
    "feedback"
  ],
  "crypto": [
    "crypto",
    "token",
    "tokens",
    "coin",
    "coins",
    "cryptocurrency"
  ],
  "runtime": [
    "runtime",
    "duration",
    "length",
    "minutes",
    "duration minutes"
  ]
};

/** Superlative phrasing patterns (e.g. 'most popular' -> MAX(popularity), 'longest title' -> MAX(LENGTH(...))) */
export const BIRD_SUPERLATIVES: LearnedRule[] = [
  {
    "phrase": "most popular movie",
    "target": "MAX(movie_popularity)"
  },
  {
    "phrase": "longest movie title",
    "target": "MAX(LENGTH(movie_title))"
  },
  {
    "phrase": "movie with the most rating",
    "target": "MAX(SUM(rating_score))"
  },
  {
    "phrase": "latest movie rated",
    "target": "latest rating_date"
  },
  {
    "phrase": "worst rating",
    "target": "rating_score = 1"
  },
  {
    "phrase": "best rating score",
    "target": "rating_score = 5"
  },
  {
    "phrase": "rated with highest score",
    "target": "rating_score = 5"
  },
  {
    "phrase": "most followed list",
    "target": "MAX(list_followers)"
  },
  {
    "phrase": "list with the most number of movies",
    "target": "MAX(list_movie_number)"
  },
  {
    "phrase": "received the highest number of likes",
    "target": "MAX(critic_likes)"
  },
  {
    "phrase": "movie with highest popularity",
    "target": "MAX(movie_popularity)"
  },
  {
    "phrase": "highest amount of likes that each critic per movie has received",
    "target": "MAX(critic_likes)"
  },
  {
    "phrase": "highest number of followers",
    "target": "MAX(list_followers)"
  },
  {
    "phrase": "least number of movies",
    "target": "MIN(movie_release_year)"
  },
  {
    "phrase": "highest rating score",
    "target": "MAX(SUM(movie_id) where rating_score = '1')"
  },
  {
    "phrase": "directed at least 10 movies",
    "target": "count(direct_name)>10"
  },
  {
    "phrase": "most followers",
    "target": "Max(list_followers)"
  },
  {
    "phrase": "like the movie highest to the extent",
    "target": "rating_score = 5"
  },
  {
    "phrase": "most popular",
    "target": "Max(movie_popularity)"
  },
  {
    "phrase": "the most popular",
    "target": "Max(movie_popularity)"
  },
  {
    "phrase": "the most comments",
    "target": "Max(list_comments)"
  },
  {
    "phrase": "scored the highest",
    "target": "Max(rating_score)"
  },
  {
    "phrase": "top",
    "target": "Max(critic_likes)"
  },
  {
    "phrase": "highest average score",
    "target": "Max(Avg(rating_score))"
  },
  {
    "phrase": "top movie",
    "target": "Max(critic_comments)"
  },
  {
    "phrase": "rated the most times",
    "target": "Max(Count(movie_title))"
  },
  {
    "phrase": "the highest average score",
    "target": "Max(Avg(rating_score))"
  },
  {
    "phrase": "most release films",
    "target": "MAX(COUNT(movie_id))"
  },
  {
    "phrase": "director that made the most movies",
    "target": "MAX(COUNT(movie_id))"
  },
  {
    "phrase": "highest movie popularity",
    "target": "MAX(movie_popularity)"
  },
  {
    "phrase": "earliest user created a list",
    "target": "MIN(list_creation_date_utc)"
  },
  {
    "phrase": "posted the most lists",
    "target": "MAX(COUNT(list_id))"
  },
  {
    "phrase": "most critic comments",
    "target": "MAX(critic_comments)"
  },
  {
    "phrase": "the list that contained the most number of the movies",
    "target": "MAX(list_movie_number)"
  },
  {
    "phrase": "most movie popularity number",
    "target": "MAX(movie_popularity)"
  },
  {
    "phrase": "the highest popularity",
    "target": "MAX(movie_popularity)"
  },
  {
    "phrase": "least ratings",
    "target": "MIN(rating_score)"
  },
  {
    "phrase": "most ratings",
    "target": "MAX(rating_score)"
  },
  {
    "phrase": "most popularity movie",
    "target": "MAX(movie_popularity)"
  },
  {
    "phrase": "updated most recently",
    "target": "MAX(list_update_timestamp_utc)"
  },
  {
    "phrase": "lists with at least one follower",
    "target": "list_followers > = 1"
  },
  {
    "phrase": "at least 200 movies in the list",
    "target": "list_movie_number > 200"
  },
  {
    "phrase": "not been updated for the longest period of time",
    "target": "MIN(list_update_timestamp_utc)"
  },
  {
    "phrase": "critic received the highest amount of likes",
    "target": "MAX(critic_likes)"
  },
  {
    "phrase": "most popular movies",
    "target": "MAX(movie_popularity)"
  },
  {
    "phrase": "most popular movie of all time",
    "target": "MAX(movie_popularity)"
  },
  {
    "phrase": "oldest movies",
    "target": "MIN(rating_timestamp_utc)"
  },
  {
    "phrase": "most ordered quantity",
    "target": "order with the highest quantity where MAX(sum(qty))"
  },
  {
    "phrase": "at least 10% royalty",
    "target": "royalty > = 10"
  },
  {
    "phrase": "most year to date sales",
    "target": "MAX(ytd_sales)"
  },
  {
    "phrase": "highest quantity",
    "target": "MAX(qty)"
  },
  {
    "phrase": "least quantity",
    "target": "MIN(qty)"
  },
  {
    "phrase": "most hired employees",
    "target": "MAX(count(emp_id))"
  },
  {
    "phrase": "most title published",
    "target": "MAX(count(title_id)"
  },
  {
    "phrase": "highest job level",
    "target": "MAX(job_lvl)"
  },
  {
    "phrase": "hired the earliest",
    "target": "MIN(hire_date)"
  },
  {
    "phrase": "highest sales quantity",
    "target": "MAX(qty)"
  },
  {
    "phrase": "most expensive book",
    "target": "MAX(price)"
  },
  {
    "phrase": "highest level job",
    "target": "max_lvl"
  },
  {
    "phrase": "most pre-paid amount",
    "target": "MAX(advance)"
  },
  {
    "phrase": "highest employee",
    "target": "employee with the highest job level"
  },
  {
    "phrase": "most verbose complaint",
    "target": "MAX(ser_time)"
  },
  {
    "phrase": "earliest complaint",
    "target": "oldest ser_start"
  },
  {
    "phrase": "most five stars",
    "target": "MAX(COUNT(stars = 5))"
  },
  {
    "phrase": "most complaints",
    "target": "MAX(Complaint ID)"
  },
  {
    "phrase": "longest complaints",
    "target": "MAX(ser_time)"
  },
  {
    "phrase": "most 1-star reviews",
    "target": "MAX(COUNT(stars = 1))"
  },
  {
    "phrase": "highest number of clients",
    "target": "MAX(COUNT(client_id))"
  },
  {
    "phrase": "longest server time",
    "target": "MAX(ser_time)"
  },
  {
    "phrase": "youngest client",
    "target": "max(year, month, day)"
  },
  {
    "phrase": "most common",
    "target": "max(count(issue))"
  },
  {
    "phrase": "highest priority",
    "target": "priority = 2"
  },
  {
    "phrase": "most",
    "target": "max(count(state_abbrev))"
  },
  {
    "phrase": "second most",
    "target": "second max(client_id)"
  },
  {
    "phrase": "youngest",
    "target": "max(year, month, day)"
  },
  {
    "phrase": "most reviews",
    "target": "max(count(city))"
  },
  {
    "phrase": "oldest age",
    "target": "max(age)"
  },
  {
    "phrase": "least number of clients",
    "target": "min(count(client_id))"
  },
  {
    "phrase": "highest number of customers",
    "target": "max(count(client_id))"
  },
  {
    "phrase": "most cities",
    "target": "max(count(city))"
  },
  {
    "phrase": "oldest",
    "target": "max(age)"
  },
  {
    "phrase": "latest released",
    "target": "max(release_date)"
  },
  {
    "phrase": "highest average vote",
    "target": "max(vote_average)"
  },
  {
    "phrase": "release date of the latest movie",
    "target": "max(release_date)"
  },
  {
    "phrase": "most used keyword",
    "target": "keyword_name where max(count(keyword_name))"
  },
  {
    "phrase": "most popularity",
    "target": "max(popularity)"
  },
  {
    "phrase": "made with the most money and resources",
    "target": "max(budget)"
  },
  {
    "phrase": "have made at least 1 billion at the box office",
    "target": "revenue > 1000000000"
  },
  {
    "phrase": "most-liked by a large number of people",
    "target": "max(popularity)"
  },
  {
    "phrase": "most movies",
    "target": "max(count(company_name))"
  },
  {
    "phrase": "most money at the box office",
    "target": "max(revenue)"
  },
  {
    "phrase": "at least 200 movies",
    "target": "COUNT(company_name) > = 200"
  },
  {
    "phrase": "most recent movie",
    "target": "max(release_date)"
  },
  {
    "phrase": "revenue is at least 120,000,000",
    "target": "revenue > = 120000000"
  },
  {
    "phrase": "highest-budget film",
    "target": "max(budget)"
  },
  {
    "phrase": "highest popularity",
    "target": "max(popularity)"
  },
  {
    "phrase": "highest vote count",
    "target": "max(vote_count)"
  },
  {
    "phrase": "highest revenue",
    "target": "max(revenue)"
  },
  {
    "phrase": "most common first name",
    "target": "max(count(person_name))"
  },
  {
    "phrase": "longest runtime",
    "target": "max(runtime)"
  },
  {
    "phrase": "most common keyword",
    "target": "max(count(keyword_name))"
  },
  {
    "phrase": "least common genre",
    "target": "min(count(genre_name))"
  },
  {
    "phrase": "highest budget",
    "target": "max(budget)"
  },
  {
    "phrase": "most keywords",
    "target": "max(count(keyword_id))"
  },
  {
    "phrase": "most people",
    "target": "max(count(department_id))"
  },
  {
    "phrase": "highest sampling time",
    "target": "max(SampledAt)"
  },
  {
    "phrase": "most followed repository",
    "target": "max(Forks)"
  },
  {
    "phrase": "highest number of solution path",
    "target": "max(count(Path))"
  },
  {
    "phrase": "most liked",
    "target": "max(Stars)"
  },
  {
    "phrase": "highest processed time",
    "target": "max(ProcessedTime)"
  },
  {
    "phrase": "longest amount of processed time",
    "target": "max(ProcessedTime)"
  },
  {
    "phrase": "highest number of solution paths",
    "target": "max(count(Path))"
  },
  {
    "phrase": "most popular repository",
    "target": "max(Watchers)"
  },
  {
    "phrase": "most people like",
    "target": "max(Stars)"
  },
  {
    "phrase": "longest processed time",
    "target": "max(Solution.ProcessedTime)"
  },
  {
    "phrase": "repository url with most solutions",
    "target": "MAX(COUNT(Solution.Id))"
  },
  {
    "phrase": "path that is most often used",
    "target": "MAX(COUNT(Path))"
  },
  {
    "phrase": "solution with the most sw methods",
    "target": "MAX(COUNT(Lang = 'sw'))"
  },
  {
    "phrase": "repository with the most forks",
    "target": "MAX(COUNT(Forks))"
  },
  {
    "phrase": "repository that the most people like",
    "target": "MAX(Stars)"
  },
  {
    "phrase": "repository has the most watchers",
    "target": "MAX(Watchers)"
  },
  {
    "phrase": "repository that received the most forks",
    "target": "MAX(Forks)"
  },
  {
    "phrase": "at least one empty-loaded car run",
    "target": "load_num = 0"
  },
  {
    "phrase": "at least 4 cars",
    "target": "carsNum > = 4"
  },
  {
    "phrase": "most of the trains",
    "target": "MAX(count(id))"
  },
  {
    "phrase": "which load shape has the highest number",
    "target": "MAX(load_shape)"
  },
  {
    "phrase": "longest screen time",
    "target": "max(screentime)"
  },
  {
    "phrase": "best quality",
    "target": "max(rating)"
  },
  {
    "phrase": "most important character",
    "target": "max(screentime)"
  },
  {
    "phrase": "least important character",
    "target": "min(screentime)"
  },
  {
    "phrase": "highest rating",
    "target": "max(rating)"
  },
  {
    "phrase": "longest screentime",
    "target": "max(screentime)"
  },
  {
    "phrase": "highest networth",
    "target": "max(networth)"
  },
  {
    "phrase": "highest net worth",
    "target": "max(NetWorth)"
  },
  {
    "phrase": "got the most like",
    "target": "Max(Likes)"
  },
  {
    "phrase": "post the most tweets",
    "target": "Max(Count(TweetID))"
  },
  {
    "phrase": "tweet with the most likes",
    "target": "Max(Likes)"
  },
  {
    "phrase": "seen by the most number of unique users",
    "target": "Max(Reach)"
  },
  {
    "phrase": "highest klout",
    "target": "Max(Klout)"
  },
  {
    "phrase": "most likes",
    "target": "Max(Likes)"
  },
  {
    "phrase": "most tweet in en",
    "target": "Max(Count(text where Lang = 'en'))"
  },
  {
    "phrase": "country collected the most likes",
    "target": "Country where Max(Sum(Likes))"
  },
  {
    "phrase": "country with the most positive sentiment tweet",
    "target": "Country where Max(Count(Sentiment > 0))"
  },
  {
    "phrase": "users with the most tweet",
    "target": "UserID where Max(Count (TweetID))"
  },
  {
    "phrase": "the most number of unique users seeing",
    "target": "Max(Reach)"
  },
  {
    "phrase": "tweet got the most likes",
    "target": "Max(Likes)"
  },
  {
    "phrase": "tweet with most number of retweet post",
    "target": "Max(RetweetCount)"
  },
  {
    "phrase": "city with most number of tweets",
    "target": "City where Max(Count(TweetID))"
  },
  {
    "phrase": "most number of likes",
    "target": "Max(Likes)"
  },
  {
    "phrase": "the highest research capability",
    "target": "capability = 5"
  },
  {
    "phrase": "higher credit means more important in which most important",
    "target": "MAX(credit)"
  },
  {
    "phrase": "the most difficult course",
    "target": "MAX(diff)"
  },
  {
    "phrase": "the highest intelligence",
    "target": "MAX(intelligence)"
  },
  {
    "phrase": "the most popular professors",
    "target": "prof_id where MAX(popularity)"
  },
  {
    "phrase": "student with the highest gpa",
    "target": "student_id where MAX(gpa)"
  },
  {
    "phrase": "professor with the highest research ability",
    "target": "prof_id where MAX(capability)"
  },
  {
    "phrase": "most difficult course",
    "target": "MAX(diff)"
  },
  {
    "phrase": "highest satisfaction",
    "target": "MAX(sat)"
  },
  {
    "phrase": "highest capability",
    "target": "MAX(capability)"
  },
  {
    "phrase": "highest salary",
    "target": "salary = 'high'"
  },
  {
    "phrase": "highest teaching ability",
    "target": "MAX(teachingability)"
  },
  {
    "phrase": "most important",
    "target": "MAX(credit)"
  },
  {
    "phrase": "most difficult",
    "target": "MAX(diff)"
  },
  {
    "phrase": "most popular professor",
    "target": "MAX(popularity)"
  },
  {
    "phrase": "most number of students",
    "target": "MAX(COUNT(student_id))"
  },
  {
    "phrase": "highest gpa",
    "target": "MAX(gpa)"
  },
  {
    "phrase": "highest teachability",
    "target": "MAX(teachability)"
  },
  {
    "phrase": "most number of professors",
    "target": "max(count(taughtBy.p_id))"
  },
  {
    "phrase": "course with most number of teachers",
    "target": "course_id = max(count(taughtBy.p_id))"
  },
  {
    "phrase": "teaches the most courses",
    "target": "max(count(course_id))"
  },
  {
    "phrase": "most number in advisor",
    "target": "max(count(p_id_dummy))"
  },
  {
    "phrase": "least amount of courses",
    "target": "min(count(course_id))"
  },
  {
    "phrase": "highest number of professional or master/graduate courses",
    "target": "max(count(taughtBy.course_id)) where courseLevel = 'Level_500'"
  },
  {
    "phrase": "highest number of professional or master/undergraduate courses",
    "target": "max(count(course.course_id)) where courseLevel = 'Level_500'"
  },
  {
    "phrase": "teaches the highest number of courses",
    "target": "max(count(taughtBy.course_id))"
  },
  {
    "phrase": "most courses",
    "target": "max(taughtBy.p_id)"
  },
  {
    "phrase": "oldest user",
    "target": "MAX(age)"
  },
  {
    "phrase": "youngest user",
    "target": "MIN(age)"
  },
  {
    "phrase": "most users belong to",
    "target": "MAX(COUNT(app_id))"
  },
  {
    "phrase": "most common device model",
    "target": "MAX(COUNT(device_id))"
  },
  {
    "phrase": "oldest event",
    "target": "MIN(timestamp)"
  },
  {
    "phrase": "highest number of users",
    "target": "MAX(COUNT(app_id))"
  },
  {
    "phrase": "oldest device user",
    "target": "MAX(age)"
  },
  {
    "phrase": "user group where most of the users belong",
    "target": "MAX(COUNT(group))"
  },
  {
    "phrase": "earliest time",
    "target": "MIN(timestamp)"
  },
  {
    "phrase": "most app users",
    "target": "MAX(COUNT(app_id))"
  },
  {
    "phrase": "most oppo users",
    "target": "MAX(COUNT(phone_brand = 'OPPO'))"
  },
  {
    "phrase": "most female users",
    "target": "MAX(COUNT(gender = 'F'))"
  },
  {
    "phrase": "most events",
    "target": "MAX(COUNT(event_id))"
  },
  {
    "phrase": "most applications are installed",
    "target": "MAX(COUNT(is_installed = 1))"
  },
  {
    "phrase": "gender that logged in the most",
    "target": "MAX(COUNT(gender))"
  },
  {
    "phrase": "age group using sm-t2558 model phones the most",
    "target": "MAX(COUNT(group WHERE device_model = 'SM-T2558'))"
  },
  {
    "phrase": "most common age group",
    "target": "MAX(COUNT(`group`))"
  },
  {
    "phrase": "brand that is most common",
    "target": "MAX(COUNT(phone_brand))"
  },
  {
    "phrase": "the most",
    "target": "max(votes)"
  },
  {
    "phrase": "the most votes",
    "target": "max(votes)"
  },
  {
    "phrase": "at least 3 awards",
    "target": "count(result) > 3"
  },
  {
    "phrase": "the highest number of keywords",
    "target": "max(count(keyword))"
  },
  {
    "phrase": "the 2nd-highest number of votes",
    "target": "second max(votes)"
  },
  {
    "phrase": "the most awards",
    "target": "max(count(award_id))"
  },
  {
    "phrase": "the highest number of crews",
    "target": "max(count(person_id))"
  },
  {
    "phrase": "the youngest person",
    "target": "max(birthdate)"
  },
  {
    "phrase": "appear the most",
    "target": "max(count(person_id))"
  },
  {
    "phrase": "worst rated",
    "target": "min(rating)"
  },
  {
    "phrase": "least enjoyed",
    "target": "stars = 1"
  },
  {
    "phrase": "the most nominations",
    "target": "max(count(episode_id where result = 'Nominee'))"
  },
  {
    "phrase": "the best television episode award",
    "target": "award = 'Best Television Episode'"
  },
  {
    "phrase": "at least two awards",
    "target": "count(role) >1"
  },
  {
    "phrase": "the most award won",
    "target": "max(episode_id where result = 'Winner')"
  },
  {
    "phrase": "the highest percentage",
    "target": "max(percent)"
  },
  {
    "phrase": "best television episode",
    "target": "award = 'Best Television Episode'"
  },
  {
    "phrase": "the highest total number of viewer votes",
    "target": "max(sum(votes))"
  },
  {
    "phrase": "awarded best television episode",
    "target": "award = 'Best Television Episode' and result = 'Winner'"
  },
  {
    "phrase": "the second highest positive viewer comments",
    "target": "rating = 8.5"
  },
  {
    "phrase": "most enjoyed by the viewers",
    "target": "stars = 10"
  },
  {
    "phrase": "the highest systolic blood pressure",
    "target": "MAX(DESCRIPTION = 'Systolic Blood Pressure') from observations"
  },
  {
    "phrase": "the longest allergy period",
    "target": "MAX(SUBTRACT((SUBSTR(STOP, - 2, 1)! = '9' then substr(STOP, length(STOP) - 1) + 2000 end), (SUBSTR(START, - 2, 1) = '9' then substr(START, length(START) - 1) + 1900 else substr(START, length(START) - 1) + 2000 end)))"
  },
  {
    "phrase": "most recently",
    "target": "MAX(START)"
  },
  {
    "phrase": "the most common allergy",
    "target": "MAX(COUNT(DESCRIPTION)) from allergies"
  },
  {
    "phrase": "the most common condition",
    "target": "MAX(COUNT(DESCRIPTION))"
  },
  {
    "phrase": "patient with the most prevalent condition",
    "target": "patient where MAX(PREVALENCE RATE)"
  },
  {
    "phrase": "the oldest patient",
    "target": "MAX(SUBTRACT(strftime('%Y', deathdate), strftime('%Y', birthdate)))"
  },
  {
    "phrase": "kind of allergy is most common",
    "target": "MAX(COUNT(DESCRIPTION)) from allergies"
  },
  {
    "phrase": "most common condition",
    "target": "MAX(COUNT(conditions.DESCRIPTION))"
  },
  {
    "phrase": "most recent care plan",
    "target": "MIN(careplans.STAR)"
  },
  {
    "phrase": "most recent medical encounter",
    "target": "MIN(encounters.DATE)"
  },
  {
    "phrase": "when a patient received her most recent vaccine",
    "target": "MAX(immunications.DATE)"
  },
  {
    "phrase": "earliest starting date of the care plan",
    "target": "MIN(careplans.START)"
  },
  {
    "phrase": "gender that is most affected",
    "target": "MAX(COUNT(gender WHERE conditions.DESCRIPTION = 'Viral sinusitis (disorder)'))"
  },
  {
    "phrase": "disease with the most occurrence",
    "target": "MAX(all_prevalences.OCCURENCES)"
  },
  {
    "phrase": "highest systolic blood pressure",
    "target": "MAX(observations.VALUE WHERE observations.DESCRIPTION = 'Systolic Blood Pressure')"
  },
  {
    "phrase": "highest prevalence percentage",
    "target": "MAX(PREVALENCE PERCENTAGE)"
  },
  {
    "phrase": "most amount of orders",
    "target": "SUM(QuantityOrdered)"
  },
  {
    "phrase": "highest paying customer",
    "target": "MAX(amount)"
  },
  {
    "phrase": "most ordered product",
    "target": "MAX(quantityOrdered)"
  },
  {
    "phrase": "highest total payment amount",
    "target": "MAX(amount)"
  },
  {
    "phrase": "highest payment",
    "target": "MAX(amount)"
  },
  {
    "phrase": "the latest",
    "target": "the most recent orderDate"
  },
  {
    "phrase": "at least 3 days before the required date",
    "target": "SUBTRACT(shippedDate, requiredDate)>3"
  },
  {
    "phrase": "the highest payment",
    "target": "max(amount)"
  },
  {
    "phrase": "the most ordered quantity product",
    "target": "productName where Max(quantityOrdered)"
  },
  {
    "phrase": "the highest price",
    "target": "MAX(priceEach)"
  },
  {
    "phrase": "the highest unit price",
    "target": "MAX(priceEach)"
  },
  {
    "phrase": "top-reviewed",
    "target": "review = 4"
  },
  {
    "phrase": "the worst rated",
    "target": "min(review)"
  },
  {
    "phrase": "the least popular",
    "target": "min(review)"
  },
  {
    "phrase": "the most restaurants",
    "target": "max(count(street_name))"
  },
  {
    "phrase": "the highest review",
    "target": "max(review)"
  },
  {
    "phrase": "the most burger restaurants",
    "target": "max(count(street_name where food_type = 'burgers' and city = 'san francisco'))"
  },
  {
    "phrase": "the most popular review",
    "target": "max(review)"
  },
  {
    "phrase": "the highest number of cities",
    "target": "max(count(city))"
  },
  {
    "phrase": "the top 4 most popular restaurant",
    "target": "top 4 max(review)"
  },
  {
    "phrase": "the most common type of food",
    "target": "max(count(food_type))"
  },
  {
    "phrase": "the highest number",
    "target": "max(count(city))"
  },
  {
    "phrase": "the highest number of branches",
    "target": "max(count(city))"
  },
  {
    "phrase": "the oldest",
    "target": "min(DOB)"
  },
  {
    "phrase": "bowling skill used by most players",
    "target": "max(count(Bowling_Skill))"
  },
  {
    "phrase": "the highest winning margin",
    "target": "max(Win_Margin)"
  },
  {
    "phrase": "the youngest",
    "target": "max(DOB)"
  },
  {
    "phrase": "the most venues",
    "target": "max(count(Venue_Id))"
  },
  {
    "phrase": "the highest number of outstanding player awards",
    "target": "max(count(Man_of_the_Match))"
  },
  {
    "phrase": "the highest number of matches",
    "target": "max(count(Season_Id))"
  },
  {
    "phrase": "the most number of matches",
    "target": "max(count(Match_Winner))"
  },
  {
    "phrase": "most of their matches",
    "target": "max(count(Venue_Id))"
  },
  {
    "phrase": "the highest number of losses",
    "target": "max(add(count(Team_1 where Team_Id = Team_1 and Team_1 <> Match_Winner), count(Team_2 where Team_Id = Team_2 and Team_2 <> Match_Winner)))"
  },
  {
    "phrase": "the highest number of roles",
    "target": "max(count(Role_Id))"
  },
  {
    "phrase": "most number of balls",
    "target": "max(Ball_Id)"
  },
  {
    "phrase": "most umpires",
    "target": "max(count(Umpire_Id))"
  },
  {
    "phrase": "most number of matches",
    "target": "max(count(Venue_Id))"
  },
  {
    "phrase": "least number",
    "target": "min(count(Win_type = 'NoResult'))"
  },
  {
    "phrase": "most versatile player",
    "target": "MAX(COUNT(Role_id))"
  },
  {
    "phrase": "most times for man of the series",
    "target": "max(count(Man_of_the_Match))"
  },
  {
    "phrase": "most players",
    "target": "max(count(Country_Id))"
  },
  {
    "phrase": "youngest player",
    "target": "max(DOB)"
  },
  {
    "phrase": "highest number of matches won",
    "target": "max(count(Match_Winner))"
  },
  {
    "phrase": "highest wager",
    "target": "max(Win_Margin)"
  },
  {
    "phrase": "won at least 5 man of the match awards",
    "target": "COUNT(Match_Id) > = 5"
  },
  {
    "phrase": "youngest player to have won the purple cap",
    "target": "min(subtract(Season_Year, DOB))"
  },
  {
    "phrase": "highest winning margin",
    "target": "MAX(win_margin)"
  },
  {
    "phrase": "highest winning margin points",
    "target": "MAX(Win_Margin)"
  },
  {
    "phrase": "the highest amount of downloads",
    "target": "MAX(totalSnatched)"
  },
  {
    "phrase": "the oldest means coming before all others in time and",
    "target": "MIN(groupYear)"
  },
  {
    "phrase": "least downloaded album",
    "target": "MIN(totalSnatched where releaseType = 'album')"
  },
  {
    "phrase": "the most downloaded single",
    "target": "MAX(totalSnatched where releaseType = 'single')"
  },
  {
    "phrase": "the most downloaded",
    "target": "MAX(totalSnatched)"
  },
  {
    "phrase": "the highest number of downloads",
    "target": "MAX(totalSnatched)"
  },
  {
    "phrase": "downloaded at least 20",
    "target": "totalSnatched ≥ 20"
  },
  {
    "phrase": "the highest",
    "target": "MAX(Value)"
  },
  {
    "phrase": "the earliest national account base year",
    "target": "MIN(NationalAccountsBaseYear)"
  },
  {
    "phrase": "with highest value",
    "target": "MAX(Value)"
  },
  {
    "phrase": "fastest growth",
    "target": "MAX(Value)"
  },
  {
    "phrase": "the highest co2 emissions",
    "target": "max(value where indicatorname = 'CO2 emissions (metric tons per capita)')"
  },
  {
    "phrase": "the highest number of infant deaths in 1971",
    "target": "max(value where indicatorname = 'Number of infant deaths' and year = '1971')"
  },
  {
    "phrase": "the latest trade data",
    "target": "LatestTradeData = '2013'"
  },
  {
    "phrase": "the highest proportion of co2 emissions from transport",
    "target": "max(value where indicatorname = 'CO2 emissions from transport (% of total fuel combustion)')"
  },
  {
    "phrase": "the highest percentage of land used for agriculture",
    "target": "max(value where IndicatorName = 'Agricultural land (% of land area)')"
  },
  {
    "phrase": "the highest percentage of rural population in the overall total population",
    "target": "max(value where indicatorname = 'Rural population (% of total population)')"
  },
  {
    "phrase": "have a latest population census in 2011",
    "target": "LatestPopulationCensus = '2011'"
  },
  {
    "phrase": "the highest co2 emissions from solid fuel consumption in kiloton",
    "target": "max(value where IndicatorName = 'CO2 emissions from solid fuel consumption (kt)')"
  },
  {
    "phrase": "the highest population in largest city",
    "target": "max(value where IndicatorName = 'Population in largest city')"
  }
];

/** Curated evidence phrase-to-SQL mappings mined from 12,000+ real query evidences */
export const BIRD_EVIDENCE_RULES: LearnedRule[] = [
  {
    "phrase": "released in the year 1945",
    "target": "movie_release_year = 1945"
  },
  {
    "phrase": "most popular movie",
    "target": "MAX(movie_popularity)"
  },
  {
    "phrase": "when it was released",
    "target": "movie_release_year"
  },
  {
    "phrase": "director for the movie",
    "target": "director_name"
  },
  {
    "phrase": "longest movie title",
    "target": "MAX(LENGTH(movie_title))"
  },
  {
    "phrase": "movie with the most rating",
    "target": "MAX(SUM(rating_score))"
  },
  {
    "phrase": "number of mubi users who loves the movie",
    "target": "movie_popularity"
  },
  {
    "phrase": "user avatar url",
    "target": "user_avatar_image_url"
  },
  {
    "phrase": "latest movie rated",
    "target": "latest rating_date"
  },
  {
    "phrase": "user is a subscriber",
    "target": "user_subscriber = 1"
  },
  {
    "phrase": "movie title rated in april 2020",
    "target": "rating_timestamp_utc LIKE '%2020-04-%'"
  },
  {
    "phrase": "user is a trial list",
    "target": "user_trialist = 1"
  },
  {
    "phrase": "worst rating",
    "target": "rating_score = 1"
  },
  {
    "phrase": "best rating score",
    "target": "rating_score = 5"
  },
  {
    "phrase": "number of mubi user who loves the movie",
    "target": "movie_popularity"
  },
  {
    "phrase": "ratings in year 2020",
    "target": "rating_timestamp_utc like '%2020%'"
  },
  {
    "phrase": "movies where users left a critic",
    "target": "critic IS NOT NULL"
  },
  {
    "phrase": "critic comments",
    "target": "critic"
  },
  {
    "phrase": "rated with highest score",
    "target": "rating_score = 5"
  },
  {
    "phrase": "movies released in year 2021",
    "target": "movie_release_year = 2021"
  },
  {
    "phrase": "sex, drink and bloodshed",
    "target": "movie title = 'Sex, Drink and Bloodshed'"
  },
  {
    "phrase": "most followed list",
    "target": "MAX(list_followers)"
  },
  {
    "phrase": "url to the list page on mubi",
    "target": "list_url"
  },
  {
    "phrase": "last update timestamp was on 2012",
    "target": "list_update_timestamp_utc BETWEEN '2012-1-1' AND '2012-12-31'"
  },
  {
    "phrase": "first created list",
    "target": "oldest list_creation_date_utc"
  },
  {
    "phrase": "paying subscriber",
    "target": "user_has_payment_method = 1"
  },
  {
    "phrase": "eligible for trial",
    "target": "user_eligible_for_trial = 1"
  },
  {
    "phrase": "movie released in 2021",
    "target": "movie_release_year = 2021"
  },
  {
    "phrase": "popularity",
    "target": "movie_popularity"
  },
  {
    "phrase": "first movie",
    "target": "oldest movie_release_year"
  },
  {
    "phrase": "user was a subscriber when he created the list",
    "target": "user_subscriber = 1"
  },
  {
    "phrase": "user who created a list for 10 consecutive years",
    "target": "user_id with list_creation_date_utc for 10 succeeding years"
  },
  {
    "phrase": "user was eligible for trial when he created the list",
    "target": "user_eligible_for_trial = 1"
  },
  {
    "phrase": "number of followers a list have",
    "target": "list_followers"
  },
  {
    "phrase": "third movie",
    "target": "third movie that has oldest movie_release_year"
  },
  {
    "phrase": "url to the movie director page on mubi",
    "target": "director_url"
  },
  {
    "phrase": "likes",
    "target": "critic_likes"
  },
  {
    "phrase": "list with the most number of movies",
    "target": "MAX(list_movie_number)"
  },
  {
    "phrase": "number of likes received",
    "target": "critic likes"
  },
  {
    "phrase": "received the highest number of likes",
    "target": "MAX(critic_likes)"
  },
  {
    "phrase": "movie with highest popularity",
    "target": "MAX(movie_popularity)"
  },
  {
    "phrase": "when the movie received its first rating score of 1",
    "target": "oldest date in rating_timestamp_utc where rating score = 1"
  },
  {
    "phrase": "user was a paying subscriber when they rated the movie",
    "target": "user_has_payment_method = 1"
  },
  {
    "phrase": "francis ford coppola",
    "target": "director_name"
  },
  {
    "phrase": "popularity of more than 1,000",
    "target": "movie_popularity >1000"
  },
  {
    "phrase": "url to the user profile image on mubi",
    "target": "user_avatar_image_url"
  },
  {
    "phrase": "4/19/2020",
    "target": "rating_date_utc"
  },
  {
    "phrase": "user 4208563",
    "target": "user_id"
  },
  {
    "phrase": "highest number of followers",
    "target": "MAX(list_followers)"
  },
  {
    "phrase": "least number of movies",
    "target": "MIN(movie_release_year)"
  },
  {
    "phrase": "highest rating score",
    "target": "MAX(SUM(movie_id) where rating_score = '1')"
  },
  {
    "phrase": "directed by buster keaton",
    "target": "director_name"
  },
  {
    "phrase": "released in 1924",
    "target": "movie_release_year = 1924"
  },
  {
    "phrase": "user profile image url",
    "target": "user_avatar_image_url"
  },
  {
    "phrase": "user 8516503",
    "target": "user_id"
  },
  {
    "phrase": "average",
    "target": "AVG(list_movie_number where user_id = 8516503)"
  },
  {
    "phrase": "the magnificent ambersons",
    "target": "movie_title"
  },
  {
    "phrase": "rating score of no more than 2",
    "target": "rating_score<2"
  },
  {
    "phrase": "url to rating",
    "target": "rating_url"
  },
  {
    "phrase": "directed at least 10 movies",
    "target": "count(direct_name)>10"
  },
  {
    "phrase": "the south",
    "target": "movie_title"
  },
  {
    "phrase": "likes received",
    "target": "critic_likes"
  },
  {
    "phrase": "popularity of more than 400 but less than 500",
    "target": "movie_popularity BETWEEN 400 AND 500"
  },
  {
    "phrase": "year it was released",
    "target": "movie_release_year"
  },
  {
    "phrase": "average rating score",
    "target": "AVG(rating_score where movie_title = 'Final Destination 6')"
  },
  {
    "phrase": "final destination 6",
    "target": "movie_title"
  },
  {
    "phrase": "updated 10 years after it was created",
    "target": "list_update_timestamp_utc > (list_creation_timestamp_utc+10)"
  },
  {
    "phrase": "description",
    "target": "list_description"
  },
  {
    "phrase": "location of the movie",
    "target": "list_url"
  },
  {
    "phrase": "created after 2010/1/1",
    "target": "list_update_timestamp_utc>'2010/1/1'"
  },
  {
    "phrase": "over 200 followers",
    "target": "list_followers>200"
  },
  {
    "phrase": "the user was a subscriber when he created the list",
    "target": "user_subscriber = 1"
  },
  {
    "phrase": "user 83373278",
    "target": "user_id = 83373278"
  },
  {
    "phrase": "movie la antena",
    "target": "movie_title = 'La Antena'"
  },
  {
    "phrase": "which year",
    "target": "movie_release_year"
  },
  {
    "phrase": "url",
    "target": "movie_url"
  },
  {
    "phrase": "more popular movie",
    "target": "higher (movie_popularity)"
  },
  {
    "phrase": "the user was a trialist when he created the list",
    "target": "user_trailist = 1"
  },
  {
    "phrase": "the user was eligible for trail when he created the list",
    "target": "user_eligile_for_trail = 1"
  },
  {
    "phrase": "user 32172230",
    "target": "user_id = 32172230"
  },
  {
    "phrase": "the user was a paying subscriber when he created the list",
    "target": "user_has_payment_method = 1"
  },
  {
    "phrase": "movie lists with over 100",
    "target": "list_movie_number >100"
  },
  {
    "phrase": "user 85981819",
    "target": "user_id = 85981819"
  },
  {
    "phrase": "most followers",
    "target": "Max(list_followers)"
  },
  {
    "phrase": "250 favourite films",
    "target": "list_title"
  },
  {
    "phrase": "last update",
    "target": "list_update_date_utc"
  },
  {
    "phrase": "avatar image",
    "target": "user_avatar_image_url"
  },
  {
    "phrase": "like the movie highest to the extent",
    "target": "rating_score = 5"
  },
  {
    "phrase": "a way of life",
    "target": "movie_title"
  },
  {
    "phrase": "imitation of life",
    "target": "movie_title"
  },
  {
    "phrase": "critics got more than 1 like",
    "target": "critic_likes >1"
  },
  {
    "phrase": "when will i be loved",
    "target": "movie_title"
  },
  {
    "phrase": "2 comments for the critic",
    "target": "critic_comments = 2"
  },
  {
    "phrase": "user 39115684",
    "target": "userid = 39115684"
  },
  {
    "phrase": "when the user rate",
    "target": "rating_timestamp_utc"
  },
  {
    "phrase": "the user was a trialist when he rated the movie",
    "target": "user_trialist = 1"
  },
  {
    "phrase": "with a critic",
    "target": "critic is not null, links to the ratings refers to rating_url"
  },
  {
    "phrase": "most popular",
    "target": "Max(movie_popularity)"
  },
  {
    "phrase": "user 58149469",
    "target": "user_id = 58149469"
  },
  {
    "phrase": "critic with 1 like",
    "target": "critic_likes = 1"
  },
  {
    "phrase": "critic with 2 comments",
    "target": "critic_comments = 2"
  },
  {
    "phrase": "rated 1 on the movie",
    "target": "rating_score = 1"
  },
  {
    "phrase": "rating after the year 2011",
    "target": "rating_timestamp_utc > '2011'"
  },
  {
    "phrase": "rating",
    "target": "rating_score"
  },
  {
    "phrase": "movies",
    "target": "movie_title"
  },
  {
    "phrase": "rated 1",
    "target": "rating_score = 1"
  },
  {
    "phrase": "tokyo eyes is movie_title, director",
    "target": "director_name"
  },
  {
    "phrase": "film released in 2007",
    "target": "movie_release_year = 2007"
  },
  {
    "phrase": "film",
    "target": "movie"
  },
  {
    "phrase": "released in 2006",
    "target": "movie_release_year = 2006"
  },
  {
    "phrase": "the most popular",
    "target": "Max(movie_popularity)"
  },
  {
    "phrase": "films",
    "target": "movies"
  },
  {
    "phrase": "released",
    "target": "movie_release_year"
  },
  {
    "phrase": "the most comments",
    "target": "Max(list_comments)"
  },
  {
    "phrase": "film released in 2008",
    "target": "movie_release_year = 2008"
  },
  {
    "phrase": "scored the highest",
    "target": "Max(rating_score)"
  },
  {
    "phrase": "top",
    "target": "Max(critic_likes)"
  },
  {
    "phrase": "more than 100 followers",
    "target": "list_followers >100"
  },
  {
    "phrase": "list created by the user in 2009",
    "target": "list_creation_date_utc = '2009'"
  },
  {
    "phrase": "for 5",
    "target": "rating_score = 5"
  },
  {
    "phrase": "cover image of user",
    "target": "user_cover_image_url"
  },
  {
    "phrase": "followers",
    "target": "list_followers"
  },
  {
    "phrase": "user 94978",
    "target": "user_id = 94978"
  },
  {
    "phrase": "scored as 5",
    "target": "rating_score = 5"
  },
  {
    "phrase": "released in 2003",
    "target": "movie_release_year = 2003"
  },
  {
    "phrase": "user 2941",
    "target": "user_id = 2941"
  },
  {
    "phrase": "the user was not a trialist when he created the list",
    "target": "user_trialist = 0"
  },
  {
    "phrase": "highest average score",
    "target": "Max(Avg(rating_score))"
  },
  {
    "phrase": "top movie",
    "target": "Max(critic_comments)"
  },
  {
    "phrase": "first list created",
    "target": "Min (list_creation_date_utc)"
  },
  {
    "phrase": "in 2020",
    "target": "rating_timestamp_utc = '2020%'"
  },
  {
    "phrase": "rated the most times",
    "target": "Max(Count(movie_title))"
  },
  {
    "phrase": "average score",
    "target": "Avg(rating_score)"
  },
  {
    "phrase": "user 59988436",
    "target": "user_id = 59988436"
  },
  {
    "phrase": "received 21 comments",
    "target": "critic_comments = 21"
  },
  {
    "phrase": "received more than 20 likes",
    "target": "critic_likes>20"
  },
  {
    "phrase": "in 2019",
    "target": "rating_timestamp_utc = 2019"
  },
  {
    "phrase": "more than 3",
    "target": "rating_score >3"
  },
  {
    "phrase": "the highest average score",
    "target": "Max(Avg(rating_score))"
  },
  {
    "phrase": "year",
    "target": "movie_release_year"
  },
  {
    "phrase": "most release films",
    "target": "MAX(COUNT(movie_id))"
  },
  {
    "phrase": "director that made the most movies",
    "target": "MAX(COUNT(movie_id))"
  },
  {
    "phrase": "highest movie popularity",
    "target": "MAX(movie_popularity)"
  },
  {
    "phrase": "paying subscribers",
    "target": "user_has_payment_method = 1"
  },
  {
    "phrase": "rating a movie after the year 2014",
    "target": "rating_date_utc>'2014%'"
  },
  {
    "phrase": "earliest user created a list",
    "target": "MIN(list_creation_date_utc)"
  },
  {
    "phrase": "didnt get any followers",
    "target": "user_subscriber = 0"
  },
  {
    "phrase": "number of followers",
    "target": "user_subscriber"
  },
  {
    "phrase": "posted the most lists",
    "target": "MAX(COUNT(list_id))"
  },
  {
    "phrase": "the list non-american films about world war ii",
    "target": "list_title = 'Non-American Films about World War II'"
  },
  {
    "phrase": "movie downfall",
    "target": "movie_title = 'Downfall'"
  },
  {
    "phrase": "rating of 4",
    "target": "rating_score = 4"
  },
  {
    "phrase": "5 ratings",
    "target": "rating_score = 5"
  },
  {
    "phrase": "name of the movie",
    "target": "movie_title"
  },
  {
    "phrase": "most critic comments",
    "target": "MAX(critic_comments)"
  },
  {
    "phrase": "at 2019/10/17 1:36:36",
    "target": "rating_timestamp_utc = '2019/10/17 1:36:36'"
  },
  {
    "phrase": "avatar of the user",
    "target": "user_avatar_image_url"
  },
  {
    "phrase": "the list vladimir vladimirovich nabokov",
    "target": "list_title = 'Vladimir Vladimirovich Nabokov'"
  },
  {
    "phrase": "portrait picture",
    "target": "user_avatar_image_url"
  },
  {
    "phrase": "the list that contained the most number of the movies",
    "target": "MAX(list_movie_number)"
  },
  {
    "phrase": "head portrait",
    "target": "user_avatar_image_url"
  },
  {
    "phrase": "most movie popularity number",
    "target": "MAX(movie_popularity)"
  },
  {
    "phrase": "4 rating",
    "target": "rating_score = 4"
  },
  {
    "phrase": "the movie freaks",
    "target": "movie_title = 'Freaks'"
  },
  {
    "phrase": "at 2013/5/4 6:33:32",
    "target": "rating_timestamp_utc = '2013-05-04 06:33:32'"
  },
  {
    "phrase": "rated 5",
    "target": "rating_score = 5"
  },
  {
    "phrase": "on 2013/5/3 5:11:17",
    "target": "rating_timestamp_utc = '2013-05-03 05:11:17'"
  },
  {
    "phrase": "1998 movie",
    "target": "movie_release_year = '1998'"
  },
  {
    "phrase": "the highest popularity",
    "target": "MAX(movie_popularity)"
  },
  {
    "phrase": "more than 13000 popularity number",
    "target": "movie_popularity > 13000"
  },
  {
    "phrase": "least ratings",
    "target": "MIN(rating_score)"
  },
  {
    "phrase": "movie one flew over the cuckoos nest",
    "target": "movie_id = 'One Flew Over the Cuckoo''s Nest'"
  },
  {
    "phrase": "got more than 3000 followers",
    "target": "list_followers > 3000"
  },
  {
    "phrase": "1988 movie",
    "target": "movie_release_year = '1998'"
  },
  {
    "phrase": "most ratings",
    "target": "MAX(rating_score)"
  },
  {
    "phrase": "released in 1995",
    "target": "movie_release_year = '1995'"
  },
  {
    "phrase": "lower than 3 ratings",
    "target": "rating_score <3"
  },
  {
    "phrase": "most popularity movie",
    "target": "MAX(movie_popularity)"
  },
  {
    "phrase": "movie go go tales",
    "target": "movie_title = 'Go Go Tales'"
  },
  {
    "phrase": "gave 5",
    "target": "rating_score = 5"
  },
  {
    "phrase": "percentage",
    "target": "DIVIDE(COUNT(rating_score = 5),COUNT(rating_score))*100"
  },
  {
    "phrase": "movie g.i. jane",
    "target": "movie_title = 'G.I. Jane'"
  },
  {
    "phrase": "subscribers",
    "target": "user_subscriber = 1"
  },
  {
    "phrase": "a shot in the dark",
    "target": "movie_title = 'A Shot in the Dark'"
  },
  {
    "phrase": "created in 2016",
    "target": "list_creation_timestamp_utc like '2016%'"
  },
  {
    "phrase": "updated most recently",
    "target": "MAX(list_update_timestamp_utc)"
  },
  {
    "phrase": "was a subscriber",
    "target": "user_subscriber = 1"
  },
  {
    "phrase": "lists with at least one follower",
    "target": "list_followers > = 1"
  },
  {
    "phrase": "at least 200 movies in the list",
    "target": "list_movie_number > 200"
  },
  {
    "phrase": "average number of followers",
    "target": "avg(list_followers)"
  },
  {
    "phrase": "have less than 50 movies in the list",
    "target": "list_movie_number <50"
  },
  {
    "phrase": "not been updated for the longest period of time",
    "target": "MIN(list_update_timestamp_utc)"
  },
  {
    "phrase": "how long it has not been updated",
    "target": "SUBTRACT(CURRENT_TIMESTAMP, list_update_timestamp_utc)"
  },
  {
    "phrase": "list titled sound and vision",
    "target": "list_title = 'Sound and Vision'"
  },
  {
    "phrase": "more than 200 followers",
    "target": "list_followers >200"
  },
  {
    "phrase": "how long the list has been created",
    "target": "SUBTRACT(CURRENT_TIMESTAMP,list_creation_timestamp_utc)"
  },
  {
    "phrase": "percentage of movies that were never been rated",
    "target": "DIVIDE(COUNT(main_movies.movie_id ! = main_ratings.movie_id),COUNT(movie_id))"
  },
  {
    "phrase": "title",
    "target": "movie_title"
  },
  {
    "phrase": "rating date",
    "target": "rating_timestamp_utc"
  },
  {
    "phrase": "between 1970 to 1980",
    "target": "movie_release_year between 1970 and 1980"
  },
  {
    "phrase": "directed by felipe cazals",
    "target": "director_name = 'Felipe Cazals'"
  },
  {
    "phrase": "realeased on 1976",
    "target": "movie_release_year = 1976"
  },
  {
    "phrase": "movie titled red blooded american girl",
    "target": "movie_title = 'Red Blooded American Girl'"
  },
  {
    "phrase": "list that has 142 comments",
    "target": "list_comments = 142"
  },
  {
    "phrase": "jeannot szwarcs",
    "target": "director_name = 'Jeannot Szwarc'"
  },
  {
    "phrase": "in the 70s",
    "target": "movie_release_year between 1970 and 1979"
  },
  {
    "phrase": "between 1/1/2010 to 12/31/2020",
    "target": "rating_timestamp_utc between '2010-01-01%' and '2020-12-31%'"
  },
  {
    "phrase": "a trialist",
    "target": "user_trialist = 1"
  },
  {
    "phrase": "movie the secret life of words",
    "target": "movie_title = 'The Secret Life of Words'"
  },
  {
    "phrase": "rating score of 3",
    "target": "rating_score = 3"
  },
  {
    "phrase": "critic received the highest amount of likes",
    "target": "MAX(critic_likes)"
  },
  {
    "phrase": "most popular movies",
    "target": "MAX(movie_popularity)"
  },
  {
    "phrase": "rating score of 5",
    "target": "rating_score = 5"
  },
  {
    "phrase": "movies of the 21st century",
    "target": "movie_release_year> = 2000"
  },
  {
    "phrase": "movie pavee lackeen: the traveller girl",
    "target": "movie_title = 'Pavee Lackeen: The Traveller Girl'"
  },
  {
    "phrase": "on 3/27/2011 at 2:06:34 am",
    "target": "rating_timestamp_utc = '2011-03-27 02:06:34'"
  },
  {
    "phrase": "between 1/1/2017 to 12/31/2017",
    "target": "rating_timestamp_utc between '2017-01-01 00:00:00' and '2017-12-31 00:00:00'"
  },
  {
    "phrase": "movie patti smith: dream of life",
    "target": "movie_title = 'Patti Smith: Dream of Life'"
  },
  {
    "phrase": "average number of number of movies",
    "target": "AVG(list_movie_number)"
  },
  {
    "phrase": "most popular movie of all time",
    "target": "MAX(movie_popularity)"
  },
  {
    "phrase": "user 57756708",
    "target": "user_id = 57756708"
  },
  {
    "phrase": "rated recently",
    "target": "MAX(rating_timestamp_utc)"
  },
  {
    "phrase": "the average rating score",
    "target": "AVG(T2.rating_score)"
  },
  {
    "phrase": "oldest movies",
    "target": "MIN(rating_timestamp_utc)"
  },
  {
    "phrase": "total quantity",
    "target": "qty"
  },
  {
    "phrase": "most ordered quantity",
    "target": "order with the highest quantity where MAX(sum(qty))"
  },
  {
    "phrase": "date",
    "target": "ord_date"
  },
  {
    "phrase": "year 1992",
    "target": "YEAR(ord_date) = 1992"
  },
  {
    "phrase": "publication date",
    "target": "pubdate"
  },
  {
    "phrase": "payment terms",
    "target": "payterms"
  },
  {
    "phrase": "at least 10% royalty",
    "target": "royalty > = 10"
  },
  {
    "phrase": "minimum range is synonym for low range which",
    "target": "lorange"
  },
  {
    "phrase": "without minimum range amount",
    "target": "lorange <> 0"
  },
  {
    "phrase": "range",
    "target": "between the low and high range"
  },
  {
    "phrase": "publisher name",
    "target": "pub_name"
  },
  {
    "phrase": "most year to date sales",
    "target": "MAX(ytd_sales)"
  },
  {
    "phrase": "range limit means high range which",
    "target": "hirange"
  },
  {
    "phrase": "the 20000 range",
    "target": "hirange<20000"
  },
  {
    "phrase": "published in year 1991",
    "target": "YEAR(pubdate) = 1991"
  },
  {
    "phrase": "sales of quantity more than 20",
    "target": "qty>20"
  },
  {
    "phrase": "store",
    "target": "stor_name"
  },
  {
    "phrase": "highest quantity",
    "target": "MAX(qty)"
  },
  {
    "phrase": "least quantity",
    "target": "MIN(qty)"
  },
  {
    "phrase": "name the publisher",
    "target": "pub_name"
  },
  {
    "phrase": "store with id 7066",
    "target": "stor_ID = '7066'"
  },
  {
    "phrase": "net 60 payment terms",
    "target": "payterm = 'Net 60'"
  },
  {
    "phrase": "publisher id",
    "target": "pub_id"
  },
  {
    "phrase": "hired before year 1990",
    "target": "YEAR(hire_date)<1990"
  },
  {
    "phrase": "lowest job level",
    "target": "MIN(job_lvl)"
  },
  {
    "phrase": "most hired employees",
    "target": "MAX(count(emp_id))"
  },
  {
    "phrase": "maximum level in their job designation",
    "target": "job_lvl = MAX(max_lvl)"
  },
  {
    "phrase": "chief financial offer is a job description which",
    "target": "job_desc"
  },
  {
    "phrase": "not located at usa",
    "target": "country! = 'USA'"
  },
  {
    "phrase": "job description",
    "target": "job_desc"
  },
  {
    "phrase": "most title published",
    "target": "MAX(count(title_id)"
  },
  {
    "phrase": "published in 1991",
    "target": "YEAR(pubdate) = 1991"
  },
  {
    "phrase": "published by",
    "target": "pub_name"
  },
  {
    "phrase": "job level greater than 200",
    "target": "job_lvl>200"
  },
  {
    "phrase": "business title",
    "target": "title under business where type = 'business'"
  },
  {
    "phrase": "year to date sales",
    "target": "ytd_sales"
  },
  {
    "phrase": "not on contract",
    "target": "contract = 0"
  },
  {
    "phrase": "on contract",
    "target": "contract = 1"
  },
  {
    "phrase": "editor or auditor are job description which",
    "target": "job_desc"
  },
  {
    "phrase": "managing editor is a job description which",
    "target": "job_desc"
  },
  {
    "phrase": "highest job level",
    "target": "MAX(job_lvl)"
  },
  {
    "phrase": "hired the earliest",
    "target": "MIN(hire_date)"
  },
  {
    "phrase": "highest sales quantity",
    "target": "MAX(qty)"
  },
  {
    "phrase": "store name",
    "target": "stor_name"
  },
  {
    "phrase": "most expensive book",
    "target": "MAX(price)"
  },
  {
    "phrase": "are over $15",
    "target": "price>15"
  },
  {
    "phrase": "business books",
    "target": "type = 'business'"
  },
  {
    "phrase": "job level",
    "target": "job_lvl"
  },
  {
    "phrase": "highest level job",
    "target": "max_lvl"
  },
  {
    "phrase": "cheapest book",
    "target": "MIN(price)"
  },
  {
    "phrase": "most pre-paid amount",
    "target": "MAX(advance)"
  },
  {
    "phrase": "highest employee",
    "target": "employee with the highest job level"
  },
  {
    "phrase": "job title means job description which",
    "target": "job_desc"
  },
  {
    "phrase": "max level for his position",
    "target": "max_lvl"
  },
  {
    "phrase": "order happened on",
    "target": "ord_date"
  },
  {
    "phrase": "sold on",
    "target": "ord_date"
  },
  {
    "phrase": "sales in the store",
    "target": "ord_num"
  },
  {
    "phrase": "sell in 1993",
    "target": "YEAR(ord_date) = 1993"
  },
  {
    "phrase": "publisher and designer are job descriptions which",
    "target": "job_desc"
  },
  {
    "phrase": "orders in 1994",
    "target": "YEAR(ord_date) = 1994"
  },
  {
    "phrase": "order quantity",
    "target": "number of order expressed by ord_num"
  },
  {
    "phrase": "eric the read books is a publisher which",
    "target": "pub_name"
  },
  {
    "phrase": "marketing manager is a job description which",
    "target": "job_desc"
  },
  {
    "phrase": "publisher",
    "target": "pub_name"
  },
  {
    "phrase": "about the title",
    "target": "notes"
  },
  {
    "phrase": "sold more than average",
    "target": "qty > AVG(qty)"
  },
  {
    "phrase": "california",
    "target": "state = 'CA\""
  },
  {
    "phrase": "day received",
    "target": "\"Date received\""
  },
  {
    "phrase": "most verbose complaint",
    "target": "MAX(ser_time)"
  },
  {
    "phrase": "earliest complaint",
    "target": "oldest ser_start"
  },
  {
    "phrase": "on 2017/3/22",
    "target": "\"Date received\" = '2017-03-22'"
  },
  {
    "phrase": "more urgent",
    "target": "MAX(priority)"
  },
  {
    "phrase": "male",
    "target": "sex = 'Male'"
  },
  {
    "phrase": "detailed product",
    "target": "\"sub-product\""
  },
  {
    "phrase": "on 2014/7/3",
    "target": "\"Date received\" = '2014-07-03'"
  },
  {
    "phrase": "on 2016/10/28",
    "target": "Date received = '2016-10-28'"
  },
  {
    "phrase": "on 2017/3/27",
    "target": "\"Date received\" = '2017-03-27'"
  },
  {
    "phrase": "michal",
    "target": "server = 'MICHAL'"
  },
  {
    "phrase": "how long did the complaint filed last",
    "target": "ser_time"
  },
  {
    "phrase": "complaints are still in progress",
    "target": "\"Company response to consumer\" = 'In progress'"
  },
  {
    "phrase": "did not receive a timely response",
    "target": "\"Timely response?\" = 'No'"
  },
  {
    "phrase": "new york",
    "target": "city = 'New York'"
  },
  {
    "phrase": "credit cards",
    "target": "Product = 'Credit card'"
  },
  {
    "phrase": "3 consecutive years starting from 2015",
    "target": "\"Date received\" BETWEEN 2015 AND 2017"
  },
  {
    "phrase": "serve time",
    "target": "ser_time"
  },
  {
    "phrase": "on 2017/2/22",
    "target": "\"Date received\" = '2017-02-22'"
  },
  {
    "phrase": "full name of the state",
    "target": "state_name"
  },
  {
    "phrase": "detailed issue",
    "target": "Sub-issue"
  },
  {
    "phrase": "on 2016/5/20",
    "target": "Date received = '2016-05-20'"
  },
  {
    "phrase": "on 2012/5/18",
    "target": "\"Date received\" = '2012-05-18'"
  },
  {
    "phrase": "on 2018/9/11",
    "target": "Date = '2017-07-22'"
  },
  {
    "phrase": "jacksonville",
    "target": "city = 'Jacksonville'"
  },
  {
    "phrase": "on 2017/7/22",
    "target": "Date = '2017-07-22'"
  },
  {
    "phrase": "indianapolis",
    "target": "state = 'Indianapolis'"
  },
  {
    "phrase": "on 2016/10/7",
    "target": "Date = '2013-04-04'"
  },
  {
    "phrase": "eagle capital",
    "target": "Product = 'Eagle Capital'"
  },
  {
    "phrase": "on 2013/4/4",
    "target": "Date = '2013-04-04'"
  },
  {
    "phrase": "complaint call",
    "target": "Complaint ID"
  },
  {
    "phrase": "females",
    "target": "sex = 'Female'"
  },
  {
    "phrase": "consent provided by the customer",
    "target": "\"Consumer consent provided?\" = 'Consent provided'"
  },
  {
    "phrase": "urgent complaints",
    "target": "priority = 2"
  },
  {
    "phrase": "march of 2017",
    "target": "\"Date received\" BETWEEN '2017-01-01' AND '2017-01-31'"
  },
  {
    "phrase": "elderly clients",
    "target": "age > 65"
  },
  {
    "phrase": "most five stars",
    "target": "MAX(COUNT(stars = 5))"
  },
  {
    "phrase": "email id",
    "target": "email"
  },
  {
    "phrase": "calls were hung",
    "target": "outcome = 'Hang'"
  },
  {
    "phrase": "submitted the complaint via fax",
    "target": "\"Submitted via\" = 'fax'"
  },
  {
    "phrase": "teenage",
    "target": "age BETWEEN 12 AND 20"
  },
  {
    "phrase": "female",
    "target": "sex = 'female'"
  },
  {
    "phrase": "born between 1980 and 2000",
    "target": "year BETWEEN 1980 AND 2000"
  },
  {
    "phrase": "complained through",
    "target": "\"Submitted via\""
  },
  {
    "phrase": "medium",
    "target": "\"Submitted via\""
  },
  {
    "phrase": "most complaints",
    "target": "MAX(Complaint ID)"
  },
  {
    "phrase": "florida",
    "target": "state = 'florida'"
  },
  {
    "phrase": "new bedford",
    "target": "city = 'New Bedford'"
  },
  {
    "phrase": "closed with explanation",
    "target": "Company response to consumer = 'Closed with explanation'"
  },
  {
    "phrase": "houston",
    "target": "city = 'Houston'"
  },
  {
    "phrase": "service members",
    "target": "client.client_id"
  },
  {
    "phrase": "syracuse",
    "target": "city = 'Syracuse'"
  },
  {
    "phrase": "elderly",
    "target": "age > 65"
  },
  {
    "phrase": "middle-aged",
    "target": "age BETWEEN 35 AND 55"
  },
  {
    "phrase": "id number",
    "target": "\"Complaint ID\""
  },
  {
    "phrase": "longest complaints",
    "target": "MAX(ser_time)"
  },
  {
    "phrase": "email account other than gmail.com",
    "target": "email not like '%@gmail.com'"
  },
  {
    "phrase": "did not give their consent permission",
    "target": "Consumer consent provided is null, 'N/A', or empty"
  },
  {
    "phrase": "id of the complaints",
    "target": "\"Complaint ID\""
  },
  {
    "phrase": "on 25/09/2014",
    "target": "\"Date sent to company\" = '2014-09-25'"
  },
  {
    "phrase": "not in process with an agent",
    "target": "outcome ! = 'AGENT'"
  },
  {
    "phrase": "credit card",
    "target": "Product = 'Credit Card'"
  },
  {
    "phrase": "sharon",
    "target": "server = 'SHARON'"
  },
  {
    "phrase": "most 1-star reviews",
    "target": "MAX(COUNT(stars = 1))"
  },
  {
    "phrase": "more problems with certificate",
    "target": "MAX(COUNT(\"Sub-product\" = '(CD) Certificate of deposit'))"
  },
  {
    "phrase": "billing dispute",
    "target": "issue = 'Billing disputes'"
  },
  {
    "phrase": "ps-type complaint",
    "target": "type = 'PS'"
  },
  {
    "phrase": "served by",
    "target": "server"
  },
  {
    "phrase": "eagle national mortgage",
    "target": "Product = 'Eagle National Mortgage'"
  },
  {
    "phrase": "name",
    "target": "first"
  },
  {
    "phrase": "provided consent",
    "target": "\"Consumer consent provided?\" not in ('N/A', null, 'empty')"
  },
  {
    "phrase": "largest number of complaints",
    "target": "MAX(COUNT(\"Complaint ID\") WHERE priority = 0)"
  },
  {
    "phrase": "women",
    "target": "sex = 'Female'"
  },
  {
    "phrase": "served after 3 pm",
    "target": "ser_time BETWEEN '15:00:01' AND '23:59:59'"
  },
  {
    "phrase": "received a timely response",
    "target": "\"Timely response?\" = 'Yes'"
  },
  {
    "phrase": "served in 5 minutes or less",
    "target": "ser_time < '00:05:00'"
  },
  {
    "phrase": "dorit",
    "target": "server = 'DORIT'"
  },
  {
    "phrase": "responded with an explanation",
    "target": "\"Company response to consumer\" = 'Closed with explanation'"
  },
  {
    "phrase": "made by",
    "target": "\"Submitted via\""
  },
  {
    "phrase": "between 30 and 50 years",
    "target": "age BETWEEN 30 AND 50"
  },
  {
    "phrase": "include the word great",
    "target": "Review like '%Great%'"
  },
  {
    "phrase": "have dispute",
    "target": "\"Consumer disputed?\" = 'Yes'"
  },
  {
    "phrase": "sent through",
    "target": "\"Submitted via\""
  },
  {
    "phrase": "not sent through web",
    "target": "\"Submitted via\" ! = 'Web'"
  },
  {
    "phrase": "complaints narratives",
    "target": "\"Consumer complaint narrative\""
  },
  {
    "phrase": "gmail.com email",
    "target": "email like '%gmail.com'"
  },
  {
    "phrase": "in february 2017",
    "target": "\"Date received\" BETWEEN '2017-01-02' AND '2017-02-28'"
  },
  {
    "phrase": "oregon",
    "target": "state = 'Oregon'"
  },
  {
    "phrase": "sent their complaints by",
    "target": "\"Submitted via\""
  },
  {
    "phrase": "norwalk",
    "target": "city = 'Norwalk'"
  },
  {
    "phrase": "highest number of clients",
    "target": "MAX(COUNT(client_id))"
  },
  {
    "phrase": "5-star review",
    "target": "stars = 5"
  },
  {
    "phrase": "how it was submitted",
    "target": "\"Submitted via\""
  },
  {
    "phrase": "how long",
    "target": "ser_time"
  },
  {
    "phrase": "longest server time",
    "target": "MAX(ser_time)"
  },
  {
    "phrase": "submitted complaints via fax",
    "target": "\"Submitted via\" = 'Fax'"
  },
  {
    "phrase": "without seeking their permission",
    "target": "\"Consumer consent provided?\" in (null, 'N/A' or 'empty')"
  },
  {
    "phrase": "birth date",
    "target": "year, month, day"
  },
  {
    "phrase": "youngest client",
    "target": "max(year, month, day)"
  },
  {
    "phrase": "no dispute",
    "target": "Consumer disputed? = 'No'"
  },
  {
    "phrase": "non-timely response",
    "target": "Timely response? = 'No'"
  },
  {
    "phrase": "longer than 15 minutes",
    "target": "ser_time > '00:15:00'"
  },
  {
    "phrase": "most common",
    "target": "max(count(issue))"
  },
  {
    "phrase": "highest priority",
    "target": "priority = 2"
  },
  {
    "phrase": "full name",
    "target": "first, last"
  },
  {
    "phrase": "social number",
    "target": "social"
  },
  {
    "phrase": "most",
    "target": "max(count(state_abbrev))"
  },
  {
    "phrase": "1 star review",
    "target": "Stars = 1"
  },
  {
    "phrase": "address",
    "target": "address_1, address_2"
  },
  {
    "phrase": "via postal mail",
    "target": "Submitted via = 'Postal mail'"
  },
  {
    "phrase": "march 14 2012",
    "target": "Date received = '2012-03-14'"
  },
  {
    "phrase": "phone complaint",
    "target": "Submitted via = 'Phone'"
  },
  {
    "phrase": "late response",
    "target": "Timely response? = 'No'"
  },
  {
    "phrase": "region",
    "target": "division"
  },
  {
    "phrase": "second most",
    "target": "second max(client_id)"
  },
  {
    "phrase": "owner",
    "target": "first, middle, last"
  },
  {
    "phrase": "on 9/11/2013",
    "target": "Date received = '2013-09-11'"
  },
  {
    "phrase": "teenager",
    "target": "13 < age < = 19"
  },
  {
    "phrase": "adult",
    "target": "19 < age < = 65"
  },
  {
    "phrase": "elder",
    "target": "age < = 65"
  },
  {
    "phrase": "indianapolis city",
    "target": "city = 'Indianapolis'"
  },
  {
    "phrase": "google account",
    "target": "email like '%@gmail.com'"
  },
  {
    "phrase": "microsoft account",
    "target": "email like '%@outlook.com'"
  },
  {
    "phrase": "first name",
    "target": "first"
  },
  {
    "phrase": "last name",
    "target": "last"
  },
  {
    "phrase": "new york city",
    "target": "city = 'New York City'"
  },
  {
    "phrase": "disputed the response",
    "target": "Consumer disputed? = 'Yes'"
  },
  {
    "phrase": "in 1931",
    "target": "year = 1931"
  },
  {
    "phrase": "server time of 20 minutes and above",
    "target": "ser_time > '00:20:00'"
  },
  {
    "phrase": "0 priority",
    "target": "priority = 0"
  },
  {
    "phrase": "first name start with alphabet b",
    "target": "first like 'B%'"
  },
  {
    "phrase": "did not receive timely response",
    "target": "Timely response? = 'No'"
  },
  {
    "phrase": "elder client",
    "target": "age > 65"
  },
  {
    "phrase": "about credit card",
    "target": "Product = 'Credit Card'"
  },
  {
    "phrase": "server time of below 10 minutes",
    "target": "ser_time < '00:10:00'"
  },
  {
    "phrase": "sent via fax",
    "target": "Submitted via = 'Fax'"
  },
  {
    "phrase": "issue about balance transfer",
    "target": "Issue = 'Balance transfer'"
  },
  {
    "phrase": "response closed with relief",
    "target": "Company response to consumer = 'Closed with relief'"
  },
  {
    "phrase": "final phone number",
    "target": "phonefinal"
  },
  {
    "phrase": "from 1/1/2014 to 12/30/2014",
    "target": "Date received between '2014-01-01' and '2014-12-30'"
  },
  {
    "phrase": "between 1/1/2017 and 4/1/2017",
    "target": "Date received between '2017-01-01' and '2017-04-01'"
  },
  {
    "phrase": "average server time",
    "target": "avg(ser_time)"
  },
  {
    "phrase": "credit card customer",
    "target": "product = 'Credit card'"
  },
  {
    "phrase": "about overlimit fees",
    "target": "issue = 'Overlimit fee'"
  },
  {
    "phrase": "in middle atlantic",
    "target": "division = 'Middle Atlantic'"
  },
  {
    "phrase": "no more than 18",
    "target": "age < 18"
  },
  {
    "phrase": "youngest",
    "target": "max(year, month, day)"
  },
  {
    "phrase": "in indianapolis",
    "target": "city = 'Indianapolis'"
  },
  {
    "phrase": "5-star rating",
    "target": "Stars = 5"
  },
  {
    "phrase": "in 2016",
    "target": "Date like '2016%'"
  },
  {
    "phrase": "most reviews",
    "target": "max(count(city))"
  },
  {
    "phrase": "the pacific",
    "target": "division = 'Pacific'"
  },
  {
    "phrase": "companys response",
    "target": "'Company response to consumer'"
  },
  {
    "phrase": "older than 30",
    "target": "age > 30"
  },
  {
    "phrase": "oldest age",
    "target": "max(age)"
  },
  {
    "phrase": "the middle atlantic",
    "target": "division = 'Middle Atlantic'"
  },
  {
    "phrase": "in south atlantic",
    "target": "division = 'South Atlantic'"
  },
  {
    "phrase": "average age",
    "target": "avg(age)"
  },
  {
    "phrase": "least number of clients",
    "target": "min(count(client_id))"
  },
  {
    "phrase": "the northeast",
    "target": "Region = 'Northeast'"
  },
  {
    "phrase": "microsoft email",
    "target": "email like '%@outlook.com'"
  },
  {
    "phrase": "in north central",
    "target": "Region = 'North Central'"
  },
  {
    "phrase": "highest number of customers",
    "target": "max(count(client_id))"
  },
  {
    "phrase": "over the age of 60",
    "target": "age > 60"
  },
  {
    "phrase": "in 2017",
    "target": "year(Date received) = 2017"
  },
  {
    "phrase": "state",
    "target": "state_abbrev"
  },
  {
    "phrase": "most cities",
    "target": "max(count(city))"
  },
  {
    "phrase": "7/3/2014",
    "target": "Date received = '2014-07-03'"
  },
  {
    "phrase": "in 2012",
    "target": "Date received LIKE'2012%'"
  },
  {
    "phrase": "in omaha",
    "target": "city = 'Omaha'"
  },
  {
    "phrase": "from 2012 to 2015",
    "target": "Date received BETWEEN 2012 AND 2015"
  },
  {
    "phrase": "submitted via email",
    "target": "Submitted via = 'Email'"
  },
  {
    "phrase": "in progress",
    "target": "Company response to consumer = 'In progress'"
  },
  {
    "phrase": "in 2015",
    "target": "Date received LIKE'2015%'"
  },
  {
    "phrase": "about billing disputes",
    "target": "Issue = 'Billing disputes'"
  },
  {
    "phrase": "portland",
    "target": "city = 'Portland'"
  },
  {
    "phrase": "in 2014",
    "target": "Date received LIKE'2014%'"
  },
  {
    "phrase": "delay over 5 days",
    "target": "subtract(Date sent to company, Date received) > 5"
  },
  {
    "phrase": "received in 2012",
    "target": "Date received LIKE '2012%'"
  },
  {
    "phrase": "submitted through email",
    "target": "Submitted via = 'Email'"
  },
  {
    "phrase": "april 16, 2014",
    "target": "Date received = '2014-04-16'"
  },
  {
    "phrase": "submitted through fax",
    "target": "Submitted via = 'Fax'"
  },
  {
    "phrase": "indiana",
    "target": "state_abbrev = 'IN'"
  },
  {
    "phrase": "in year 2015",
    "target": "Date received LIKE '2015%'"
  },
  {
    "phrase": "timely response",
    "target": "Timely response?\" = 'Yes'"
  },
  {
    "phrase": "closed with an explanation",
    "target": "Company response to consumer = 'Closed with explanation'"
  },
  {
    "phrase": "1 star",
    "target": "Stars = 1"
  },
  {
    "phrase": "on march 14, 2016",
    "target": "Date = '2016-03-14'"
  },
  {
    "phrase": "newton",
    "target": "city = 'Newton'"
  },
  {
    "phrase": "massachusetts",
    "target": "state_abbrev = 'MA'"
  },
  {
    "phrase": "5 star",
    "target": "Stars = 5"
  },
  {
    "phrase": "nashville",
    "target": "city = 'Nashville'"
  },
  {
    "phrase": "tennessee",
    "target": "state_abbrev = 'TN'"
  },
  {
    "phrase": "age 25 and below",
    "target": "age < 25"
  },
  {
    "phrase": "on march 2017",
    "target": "Date received LIKE '%03%' AND Date received LIKE '2017%'"
  },
  {
    "phrase": "5 stars",
    "target": "Stars = 5"
  },
  {
    "phrase": "on december 17 2017",
    "target": "Date = '2017-12-17'"
  },
  {
    "phrase": "oldest",
    "target": "max(age)"
  },
  {
    "phrase": "submitted via call",
    "target": "Submitted via = 'Phone'"
  },
  {
    "phrase": "age greater than the 60% of average age",
    "target": "age > multiply(avg(age) , 0.6)"
  },
  {
    "phrase": "names of the production company",
    "target": "movie_company"
  },
  {
    "phrase": "movie four rooms",
    "target": "title = 'Four Rooms'"
  },
  {
    "phrase": "universal pictures",
    "target": "company_name = 'Universal Pictures'"
  },
  {
    "phrase": "latest released",
    "target": "max(release_date)"
  },
  {
    "phrase": "name of the director of photography",
    "target": "person_name where job = 'Director of Photography'"
  },
  {
    "phrase": "pirates of the caribbean: at worlds end",
    "target": "title = 'Pirates of the Caribbean: At World''s End'"
  },
  {
    "phrase": "movie pirates of the caribbean: at worlds end",
    "target": "title = 'Pirates of the Caribbean: At World''s End'"
  },
  {
    "phrase": "names",
    "target": "person_name"
  },
  {
    "phrase": "worked as producer",
    "target": "job = 'Producer'"
  },
  {
    "phrase": "producers",
    "target": "job = 'Producer'"
  },
  {
    "phrase": "director of photography",
    "target": "job = 'Director of Photography'"
  },
  {
    "phrase": "highest average vote",
    "target": "max(vote_average)"
  },
  {
    "phrase": "release date of the latest movie",
    "target": "max(release_date)"
  },
  {
    "phrase": "vote average is over 8.0",
    "target": "vote_average > 5"
  },
  {
    "phrase": "revenue of 559852396",
    "target": "revenue = '559852396'"
  },
  {
    "phrase": "days of thunder",
    "target": "title = 'Days of Thunder'"
  },
  {
    "phrase": "directed by",
    "target": "job = 'Director'"
  },
  {
    "phrase": "i hope they serve beer in hell",
    "target": "title = 'I Hope They Serve Beer in Hell'"
  },
  {
    "phrase": "land of the dead",
    "target": "title = 'Land of the Dead'"
  },
  {
    "phrase": "director",
    "target": "person_name where job = 'Director'"
  },
  {
    "phrase": "paramount animation",
    "target": "company_name = 'Paramount Animation'"
  },
  {
    "phrase": "spider-man 3",
    "target": "title = 'Spider-Man 3'"
  },
  {
    "phrase": "most used keyword",
    "target": "keyword_name where max(count(keyword_name))"
  },
  {
    "phrase": "the amityville horror",
    "target": "title = 'The Amityville Horror'"
  },
  {
    "phrase": "movie crazy heart",
    "target": "title = 'Crazy Heart'"
  },
  {
    "phrase": "production company",
    "target": "company_name"
  },
  {
    "phrase": "saving the world as the keyword",
    "target": "keyword_name = 'saving the world'"
  },
  {
    "phrase": "produced by cruel and unusual films",
    "target": "company_name = 'Cruel and Unusual Films'"
  },
  {
    "phrase": "most popularity",
    "target": "max(popularity)"
  },
  {
    "phrase": "movie reign of fire",
    "target": "title = 'Reign of Fire'"
  },
  {
    "phrase": "which department",
    "target": "department_name"
  },
  {
    "phrase": "bride wars",
    "target": "title = 'Bride Wars'"
  },
  {
    "phrase": "made with the most money and resources",
    "target": "max(budget)"
  },
  {
    "phrase": "have made at least 1 billion at the box office",
    "target": "revenue > 1000000000"
  },
  {
    "phrase": "when the first movie",
    "target": "release_date where min(release_date)"
  },
  {
    "phrase": "most-liked by a large number of people",
    "target": "max(popularity)"
  },
  {
    "phrase": "who is the person",
    "target": "person_name"
  },
  {
    "phrase": "crew id 1325273",
    "target": "person_id = 1325273"
  },
  {
    "phrase": "name of the production company",
    "target": "company_name"
  },
  {
    "phrase": "most movies",
    "target": "max(count(company_name))"
  },
  {
    "phrase": "captain jack sparrow",
    "target": "character_name = 'Captain Jack Sparrow'"
  },
  {
    "phrase": "pirates of the caribbean movies",
    "target": "title LIKE 'Pirates of the Carribbean%'"
  },
  {
    "phrase": "walt disney pictures",
    "target": "company_name = 'Walt Disney Pictures'"
  },
  {
    "phrase": "universal studios",
    "target": "company_name = 'Universal Studios'"
  },
  {
    "phrase": "which production company",
    "target": "company_name"
  },
  {
    "phrase": "most money at the box office",
    "target": "max(revenue)"
  },
  {
    "phrase": "female crews",
    "target": "gender = 'Female'"
  },
  {
    "phrase": "mr. smith goes to washington",
    "target": "title = 'Mr. Smith Goes to Washington'"
  },
  {
    "phrase": "names of the production companies",
    "target": "company_name"
  },
  {
    "phrase": "at least 200 movies",
    "target": "COUNT(company_name) > = 200"
  },
  {
    "phrase": "most recent movie",
    "target": "max(release_date)"
  },
  {
    "phrase": "first crime movie ever released",
    "target": "min(release_date) and genre_name = 'Crime'"
  },
  {
    "phrase": "horror movies",
    "target": "genre_name = 'Horror'"
  },
  {
    "phrase": "second film editors",
    "target": "job = 'Second Film Editor'"
  },
  {
    "phrase": "movie no. 12",
    "target": "movie_id = 12"
  },
  {
    "phrase": "animators",
    "target": "job = 'Animation'"
  },
  {
    "phrase": "movie no. 129",
    "target": "movie_id = 129"
  },
  {
    "phrase": "movie no. 19",
    "target": "movie_id = 19"
  },
  {
    "phrase": "department no. 7",
    "target": "department_id = 7"
  },
  {
    "phrase": "casts between order numbers 1 and 10",
    "target": "cast_order BETWEEN 2 AND 9"
  },
  {
    "phrase": "movie no. 285",
    "target": "movie_id = 285"
  },
  {
    "phrase": "female cast",
    "target": "gender = 'Female'"
  },
  {
    "phrase": "name of cast",
    "target": "person_name"
  },
  {
    "phrase": "movie no. 1865",
    "target": "movie_id = 1865"
  },
  {
    "phrase": "directors name",
    "target": "person_name where job = 'Director'"
  },
  {
    "phrase": "released between 1/01/1916 and 12/31/1925",
    "target": "release_date BETWEEN '1916-01-02' AND '1925-12-30'"
  },
  {
    "phrase": "released between 1/2/1990 and 12/30/2000",
    "target": "release_date BETWEEN '1990-01-02' AND '2000-12-30'"
  },
  {
    "phrase": "starred uma thurman",
    "target": "person_name = 'Uma Thurman'"
  },
  {
    "phrase": "horror films",
    "target": "genre_name = 'Horror'"
  },
  {
    "phrase": "vote average of more than 7",
    "target": "vote_average > 7"
  },
  {
    "phrase": "genre",
    "target": "genre_name"
  },
  {
    "phrase": "revenue is at least 120,000,000",
    "target": "revenue > = 120000000"
  },
  {
    "phrase": "between 2012 and 2015",
    "target": "release_date BETWEEN '2012-01-01' AND '2015-12-31'"
  },
  {
    "phrase": "indian movies",
    "target": "country_name = 'India'"
  },
  {
    "phrase": "between 1/2/1990 and 12/30/2003",
    "target": "release_date BETWEEN '1990-01-02' AND '2003-12-30'"
  },
  {
    "phrase": "revenue of more than 75,000,000",
    "target": "revenue > 75000000"
  },
  {
    "phrase": "popularity of no less than 20",
    "target": "popularity > = 20"
  },
  {
    "phrase": "highest-budget film",
    "target": "max(budget)"
  },
  {
    "phrase": "name the country",
    "target": "country_name"
  },
  {
    "phrase": "movies in latin",
    "target": "language_name = 'Latin'"
  },
  {
    "phrase": "released between 1/01/1990 and 12/31/1995",
    "target": "release_date BETWEEN '1990-01-01' AND '1995-12-31'"
  },
  {
    "phrase": "american movies",
    "target": "country_name = 'United States of America'"
  },
  {
    "phrase": "in 2006",
    "target": "release_date LIKE '2006%'"
  },
  {
    "phrase": "indian and american films",
    "target": "country_name = 'India' and country_name = 'United States of America'"
  },
  {
    "phrase": "gap between the average revenue",
    "target": "subtract(divide(sum(revenue), count(movie_id)) when country_name = 'United States of America', divide(sum(revenue), count(movie_id)) when country_name = 'India')"
  },
  {
    "phrase": "romance films",
    "target": "genre_name = 'Romance'"
  },
  {
    "phrase": "in india",
    "target": "country_name = 'India'"
  },
  {
    "phrase": "which actor",
    "target": "person_name"
  },
  {
    "phrase": "optimus prime",
    "target": "character_name = 'Optimus Prime (voice)'"
  },
  {
    "phrase": "character usaf master sgt. epps",
    "target": "character_name = 'USAF Master Sgt. Epps'"
  },
  {
    "phrase": "all companies",
    "target": "company_name"
  },
  {
    "phrase": "movie ultramarines: a warhammer 40,000 movie",
    "target": "title = 'Ultramarines: A Warhammer 40,000 Movie'"
  },
  {
    "phrase": "which movie",
    "target": "title"
  },
  {
    "phrase": "company radiant film gmbh",
    "target": "company_name = 'Radiant Film GmbH'"
  },
  {
    "phrase": "genres",
    "target": "genre_name"
  },
  {
    "phrase": "sky captain and the world of tomorrow",
    "target": "title = 'Sky Captain and the World of Tomorrow'"
  },
  {
    "phrase": "keywords",
    "target": "keyword_name"
  },
  {
    "phrase": "movie sky captain and the world of tomorrow",
    "target": "title = 'Sky Captain and the World of Tomorrow'"
  },
  {
    "phrase": "movie gojira ni-sen mireniamu",
    "target": "title = 'Gojira ni-sen mireniamu'"
  },
  {
    "phrase": "which country",
    "target": "country_name"
  },
  {
    "phrase": "keyword extremis",
    "target": "keyword_name = 'extremis'"
  },
  {
    "phrase": "france",
    "target": "country_name = 'France'"
  },
  {
    "phrase": "the director",
    "target": "person_name where job = 'Director'"
  },
  {
    "phrase": "movie transformers",
    "target": "title = 'Transformers'"
  },
  {
    "phrase": "crews",
    "target": "person_name"
  },
  {
    "phrase": "movie mad max: fury road",
    "target": "title = 'Mad Max: Fury Road'"
  },
  {
    "phrase": "from japan",
    "target": "country_name = 'Japan'"
  },
  {
    "phrase": "in the animation genre",
    "target": "genre_name = 'animation'"
  },
  {
    "phrase": "movie iron man",
    "target": "title = 'Iron Man'"
  },
  {
    "phrase": "released before 2000",
    "target": "release_date < '2000-01-01'"
  },
  {
    "phrase": "title of sin city",
    "target": "title = 'Sin City'"
  },
  {
    "phrase": "keyword of angel",
    "target": "keyword_name = 'angel'"
  },
  {
    "phrase": "which keywords",
    "target": "keyword_name"
  },
  {
    "phrase": "highest popularity",
    "target": "max(popularity)"
  },
  {
    "phrase": "movie with the title of the dark knight",
    "target": "title = 'The Dark Knight'"
  },
  {
    "phrase": "genre of thriller",
    "target": "genre_name = 'Thriller'"
  },
  {
    "phrase": "rumoured movie",
    "target": "movie_status = 'rumoured'"
  },
  {
    "phrase": "genre of drama",
    "target": "genre_name = 'Drama'"
  },
  {
    "phrase": "lowest revenue",
    "target": "min(revenue)"
  },
  {
    "phrase": "runtime of only 14 minutes",
    "target": "runtime = 14"
  },
  {
    "phrase": "well-received by the audiences",
    "target": "max(vote_average)"
  },
  {
    "phrase": "tagline of a long time ago in a galaxy far, far away…",
    "target": "tagline = 'A long time ago in a galaxy far, far away…'"
  },
  {
    "phrase": "title of pirates of the caribbean: dead mans chest",
    "target": "title = 'Pirates of the Caribbean: Dead Man''s Chest'"
  },
  {
    "phrase": "produced in canada",
    "target": "country_name = 'Canada'"
  },
  {
    "phrase": "keyword of video game",
    "target": "keyword_name = 'video game'"
  },
  {
    "phrase": "keyword of civil war",
    "target": "keyword_name = 'civil war'"
  },
  {
    "phrase": "highest vote count",
    "target": "max(vote_count)"
  },
  {
    "phrase": "zero-budget",
    "target": "budget = 0"
  },
  {
    "phrase": "highest revenue",
    "target": "max(revenue)"
  },
  {
    "phrase": "id of the production company",
    "target": "company_id"
  },
  {
    "phrase": "movie gladiator",
    "target": "title = 'Gladiator'"
  },
  {
    "phrase": "ids of the production companies",
    "target": "company_id"
  },
  {
    "phrase": "movies in 1916",
    "target": "release_date LIKE '1916%'"
  },
  {
    "phrase": "produced by lucasfil",
    "target": "company_name = 'Lucasfilm'"
  },
  {
    "phrase": "warner bros. pictures movies",
    "target": "company_name = 'Warner Bros. Pictures'"
  },
  {
    "phrase": "produced by twentieth century fox film corporation",
    "target": "company_name = 'Twentieth Century Fox Film Corporation'"
  },
  {
    "phrase": "movie walk the line",
    "target": "title = 'Walk the Line'"
  },
  {
    "phrase": "language",
    "target": "language_name"
  },
  {
    "phrase": "movie cera una volta il west",
    "target": "title = 'C''era una volta il West'"
  },
  {
    "phrase": "post-production movies",
    "target": "movie_status = 'Post Production'"
  },
  {
    "phrase": "nederlands",
    "target": "language_name = 'Nederlands'"
  },
  {
    "phrase": "polski movies",
    "target": "language_name = 'Polski'"
  },
  {
    "phrase": "bahasa indonesia movies",
    "target": "language_name = 'Bahasa indonesia'"
  },
  {
    "phrase": "english",
    "target": "language_name = 'English'"
  },
  {
    "phrase": "latin",
    "target": "language_name = 'Latin'"
  },
  {
    "phrase": "made by fantasy films",
    "target": "company_name = 'Fantasy Films'"
  },
  {
    "phrase": "live entertainment",
    "target": "company_name = 'Live Entertainment'"
  },
  {
    "phrase": "latin movies",
    "target": "language_name = 'Latin'"
  },
  {
    "phrase": "most common first name",
    "target": "max(count(person_name))"
  },
  {
    "phrase": "keywords with christmas in them",
    "target": "keyword_name LIKE '%christmas%'"
  },
  {
    "phrase": "longest runtime",
    "target": "max(runtime)"
  },
  {
    "phrase": "iso code",
    "target": "country_iso_code"
  },
  {
    "phrase": "kyrgyz republic",
    "target": "country_name = 'Kyrgyz Republic'"
  },
  {
    "phrase": "movie the pacifier",
    "target": "title = 'The Pacifier'"
  },
  {
    "phrase": "produced by eddie murphy productions",
    "target": "company_name = 'Eddie Murphy Productions'"
  },
  {
    "phrase": "list all the actors",
    "target": "person_name"
  },
  {
    "phrase": "characters with captain in their names",
    "target": "character_name LIKE '%captain%'"
  },
  {
    "phrase": "most common keyword",
    "target": "max(count(keyword_name))"
  },
  {
    "phrase": "movies released in 2006",
    "target": "release_date LIKE '%2006%'"
  },
  {
    "phrase": "vi as their language code",
    "target": "language_code = 'vi'"
  },
  {
    "phrase": "least common genre",
    "target": "min(count(genre_name))"
  },
  {
    "phrase": "original language",
    "target": "language_role = 'Original'"
  },
  {
    "phrase": "french movies",
    "target": "country_name = 'France'"
  },
  {
    "phrase": "characters",
    "target": "character_name"
  },
  {
    "phrase": "directors",
    "target": "job = 'Director'"
  },
  {
    "phrase": "highest budget",
    "target": "max(budget)"
  },
  {
    "phrase": "each genre",
    "target": "genre_name"
  },
  {
    "phrase": "list the film",
    "target": "title of movie"
  },
  {
    "phrase": "most keywords",
    "target": "max(count(keyword_id))"
  },
  {
    "phrase": "department",
    "target": "department_name"
  },
  {
    "phrase": "most people",
    "target": "max(count(department_id))"
  },
  {
    "phrase": "made in the us",
    "target": "country_iso_code = 'US'"
  },
  {
    "phrase": "list the movies",
    "target": "title"
  },
  {
    "phrase": "released in 1945",
    "target": "release_date LIKE '1945%'"
  },
  {
    "phrase": "belgium",
    "target": "country_name = 'Belgium'"
  },
  {
    "phrase": "somali language",
    "target": "language_name = 'Somali'"
  },
  {
    "phrase": "four rooms",
    "target": "title = 'Four Rooms'"
  },
  {
    "phrase": "open water movie",
    "target": "title = 'Open Water'"
  },
  {
    "phrase": "main actor",
    "target": "person_name where Min(cast_order)"
  },
  {
    "phrase": "camera supervisors",
    "target": "job = 'Camera Supervisor'"
  },
  {
    "phrase": "job titles",
    "target": "job"
  },
  {
    "phrase": "departments",
    "target": "department_name"
  },
  {
    "phrase": "worked as a music editor",
    "target": "job = 'Music Editor'"
  },
  {
    "phrase": "produced by the dreamworks company",
    "target": "company_name = 'DreamWorks'"
  },
  {
    "phrase": "forrest gump movie",
    "target": "title = 'Forrest Gump'"
  },
  {
    "phrase": "production companies",
    "target": "company_name"
  },
  {
    "phrase": "over 35% average running time per movie",
    "target": "divide(subtract(runtime, AVG(runtime)), AVG(runtime)) * 100 as percentage > 35"
  },
  {
    "phrase": "under keywords of woman director and independent film",
    "target": "keyword_name = 'woman director' and keyword_name = 'independent film'"
  },
  {
    "phrase": "movie dancer in the dark",
    "target": "title = 'Dancer in the Dark'"
  },
  {
    "phrase": "adventure movies",
    "target": "genre_name = 'Adventure'"
  },
  {
    "phrase": "released in 2000",
    "target": "release_date LIKE '2000%'"
  },
  {
    "phrase": "which movies",
    "target": "title"
  },
  {
    "phrase": "company paramount pictures",
    "target": "company_name = 'Paramount Pictures'"
  },
  {
    "phrase": "in 2000",
    "target": "release_date LIKE '2000%'"
  },
  {
    "phrase": "what keyword",
    "target": "keyword_name"
  },
  {
    "phrase": "finding nemo",
    "target": "title = 'Finding Nemo'"
  },
  {
    "phrase": "name the horror movies",
    "target": "title where genre_name = 'horror'"
  },
  {
    "phrase": "positive ratings greater than 7",
    "target": "vote_average > 7"
  },
  {
    "phrase": "more than 150 movies",
    "target": "COUNT(company_name) > 150"
  },
  {
    "phrase": "role",
    "target": "job"
  },
  {
    "phrase": "main actors",
    "target": "gender = 'male' and min(cast_order)"
  },
  {
    "phrase": "actor",
    "target": "person_name"
  },
  {
    "phrase": "which character",
    "target": "character_name"
  },
  {
    "phrase": "movie pirates of the caribbean: the curse of the black pearl",
    "target": "title = 'Pirates of the Caribbean: The Curse of the Black Pearl'"
  },
  {
    "phrase": "list the names",
    "target": "person_name"
  },
  {
    "phrase": "income",
    "target": "revenue"
  },
  {
    "phrase": "keyword paris",
    "target": "keyword_name = 'paris'"
  },
  {
    "phrase": "english language",
    "target": "Lang = 'en'"
  },
  {
    "phrase": "the comments for this method is xml format",
    "target": "CommentIsXml = 1"
  },
  {
    "phrase": "tokenized name",
    "target": "NameTokenized"
  },
  {
    "phrase": "task of the method",
    "target": "the second part of name deliminated by \".\""
  },
  {
    "phrase": "highest sampling time",
    "target": "max(SampledAt)"
  },
  {
    "phrase": "id number of the solution",
    "target": "SolutionId"
  },
  {
    "phrase": "more forks",
    "target": "more people follow this repository"
  },
  {
    "phrase": "most followed repository",
    "target": "max(Forks)"
  },
  {
    "phrase": "the github address of the repository",
    "target": "Url"
  },
  {
    "phrase": "highest number of solution path",
    "target": "max(count(Path))"
  },
  {
    "phrase": "id of the repository",
    "target": "RepoId"
  },
  {
    "phrase": "most liked",
    "target": "max(Stars)"
  },
  {
    "phrase": "the github address of repository",
    "target": "Url"
  },
  {
    "phrase": "highest processed time",
    "target": "max(ProcessedTime)"
  },
  {
    "phrase": "github address of repository",
    "target": "Url"
  },
  {
    "phrase": "longest amount of processed time",
    "target": "max(ProcessedTime)"
  },
  {
    "phrase": "highest number of solution paths",
    "target": "max(count(Path))"
  },
  {
    "phrase": "needs to be compiled if user wants to implement it",
    "target": "WasCompiled = 0"
  },
  {
    "phrase": "linearized sequenced of api calls",
    "target": "ApiCalls"
  },
  {
    "phrase": "most popular repository",
    "target": "max(Watchers)"
  },
  {
    "phrase": "needs to be compiled if user wants to implement",
    "target": "WasCompiled = 0"
  },
  {
    "phrase": "the time of sampling",
    "target": "SampledAt"
  },
  {
    "phrase": "the comment for this method is not xml",
    "target": "CommentsXML = 0"
  },
  {
    "phrase": "the comments for this method is xml",
    "target": "CommentsXML = 1"
  },
  {
    "phrase": "most people like",
    "target": "max(Stars)"
  },
  {
    "phrase": "github address",
    "target": "Url"
  },
  {
    "phrase": "followed by over 1000 people",
    "target": "Forks >1000"
  },
  {
    "phrase": "implemented without needs of compilation",
    "target": "WasCompiled = 1"
  },
  {
    "phrase": "longest processed time",
    "target": "max(Solution.ProcessedTime)"
  },
  {
    "phrase": "over 200 likes",
    "target": "Stars > 200"
  },
  {
    "phrase": "repository of solution no.",
    "target": "Id"
  },
  {
    "phrase": "repository",
    "target": "Repo.Id"
  },
  {
    "phrase": "solution path",
    "target": "Path"
  },
  {
    "phrase": "method",
    "target": "Name"
  },
  {
    "phrase": "processed time for its solution",
    "target": "ProcessedTime"
  },
  {
    "phrase": "repository number",
    "target": "RepoId"
  },
  {
    "phrase": "path of the solution",
    "target": "Path"
  },
  {
    "phrase": "solutions a repository contains",
    "target": "Solution.Id"
  },
  {
    "phrase": "repository url",
    "target": "Url"
  },
  {
    "phrase": "repository url with most solutions",
    "target": "MAX(COUNT(Solution.Id))"
  },
  {
    "phrase": "solutions",
    "target": "Solution.Id"
  },
  {
    "phrase": "solution",
    "target": "SolutionId"
  },
  {
    "phrase": "zh-cn",
    "target": "Lang = 'zh-cn'"
  },
  {
    "phrase": "path that is most often used",
    "target": "MAX(COUNT(Path))"
  },
  {
    "phrase": "number of watchers",
    "target": "Watchers"
  },
  {
    "phrase": "solution number",
    "target": "Solution.Id"
  },
  {
    "phrase": "solution needs to be compiled",
    "target": "WasCompiled = 0"
  },
  {
    "phrase": "path time for its solution",
    "target": "ProcessedTime"
  },
  {
    "phrase": "repository id",
    "target": "RepoID"
  },
  {
    "phrase": "solution with the most sw methods",
    "target": "MAX(COUNT(Lang = 'sw'))"
  },
  {
    "phrase": "solution no.",
    "target": "Solution.Id"
  },
  {
    "phrase": "methods",
    "target": "Name"
  },
  {
    "phrase": "repository with the most forks",
    "target": "MAX(COUNT(Forks))"
  },
  {
    "phrase": "en methods",
    "target": "lang = 'en'"
  },
  {
    "phrase": "path of solutions",
    "target": "Path"
  },
  {
    "phrase": "https://github.com/ecoffey/bebop.git",
    "target": "Url"
  },
  {
    "phrase": "ids of repositories",
    "target": "RepoId"
  },
  {
    "phrase": "solution ids",
    "target": "Solution.Id"
  },
  {
    "phrase": "url for repository",
    "target": "Url"
  },
  {
    "phrase": "repository that the most people like",
    "target": "MAX(Stars)"
  },
  {
    "phrase": "solutions path",
    "target": "Path"
  },
  {
    "phrase": "id of the solution",
    "target": "Solution.Id"
  },
  {
    "phrase": "repository has the most watchers",
    "target": "MAX(Watchers)"
  },
  {
    "phrase": "comment is xml format",
    "target": "CommentIsXml = 1"
  },
  {
    "phrase": "name of the methods",
    "target": "Name"
  },
  {
    "phrase": "repository that received the most forks",
    "target": "MAX(Forks)"
  },
  {
    "phrase": "english methods",
    "target": "lang = 'en'"
  },
  {
    "phrase": "path of solution",
    "target": "Path"
  },
  {
    "phrase": "solution id of the repository",
    "target": "solution.Id"
  },
  {
    "phrase": "method whose comment is xml format",
    "target": "CommentIsXml = 1"
  },
  {
    "phrase": "method that needs to be compiled",
    "target": "WasCompiled = 0"
  },
  {
    "phrase": "english method",
    "target": "Lang = 'en'"
  },
  {
    "phrase": "method number",
    "target": "Method_100k.Id"
  },
  {
    "phrase": "link",
    "target": "Url"
  },
  {
    "phrase": "well-known repository",
    "target": "MAX(Watchers)"
  },
  {
    "phrase": "czech language",
    "target": "Lang = 'cs'"
  },
  {
    "phrase": "language of method",
    "target": "Lang"
  },
  {
    "phrase": "processing time",
    "target": "ProcessedTime"
  },
  {
    "phrase": "intended course of action",
    "target": "Path"
  },
  {
    "phrase": "repository that did not have a comment and a summary",
    "target": "FullComment IS NULL AND Summary IS NULL"
  },
  {
    "phrase": "comment format",
    "target": "CommentIsXml"
  },
  {
    "phrase": "solution can be implemented without the need of compliation",
    "target": "WasCompiled = 1"
  },
  {
    "phrase": "xml format",
    "target": "CommentisXml, github address refers to Url"
  },
  {
    "phrase": "sampling time",
    "target": "SampledAt"
  },
  {
    "phrase": "method name",
    "target": "Name"
  },
  {
    "phrase": "summary of method",
    "target": "Summary"
  },
  {
    "phrase": "how many liked by people",
    "target": "Stars"
  },
  {
    "phrase": "language code of method",
    "target": "Lang"
  },
  {
    "phrase": "train no.1",
    "target": "train_id = 1"
  },
  {
    "phrase": "tail car",
    "target": "position = 4"
  },
  {
    "phrase": "non-regular shape",
    "target": "shape in ('elipse', 'bucket')"
  },
  {
    "phrase": "train no. 1",
    "target": "train_id = 1"
  },
  {
    "phrase": "roof open",
    "target": "roof = 'none'"
  },
  {
    "phrase": "2 wheels",
    "target": "wheels = 2"
  },
  {
    "phrase": "less than 4 cars",
    "target": "carsNum < 4"
  },
  {
    "phrase": "double sides on trains",
    "target": "sides = 'double'"
  },
  {
    "phrase": "more than 2 long cars",
    "target": "longCarsNum > 2"
  },
  {
    "phrase": "at least one empty-loaded car run",
    "target": "load_num = 0"
  },
  {
    "phrase": "short cars",
    "target": "len = 'short'"
  },
  {
    "phrase": "head cars",
    "target": "position = 1"
  },
  {
    "phrase": "flat roof",
    "target": "roof = 'flat'"
  },
  {
    "phrase": "more rectangle-shaped cars",
    "target": "MAX(rectCarsNum)"
  },
  {
    "phrase": "short",
    "target": "len = 'short'"
  },
  {
    "phrase": "4 cars run",
    "target": "position = 4"
  },
  {
    "phrase": "non-regular shaped car",
    "target": "shape in ('bucket', 'ellipse')"
  },
  {
    "phrase": "in the shape of hexagon",
    "target": "shape = 'hexagon'"
  },
  {
    "phrase": "ellipse cars",
    "target": "shape = 'ellipse'"
  },
  {
    "phrase": "long cars",
    "target": "len = 'long'"
  },
  {
    "phrase": "majority of train",
    "target": "MAX(count(id))"
  },
  {
    "phrase": "at least 4 cars",
    "target": "carsNum > = 4"
  },
  {
    "phrase": "most of the trains",
    "target": "MAX(count(id))"
  },
  {
    "phrase": "second cars",
    "target": "position = 2"
  },
  {
    "phrase": "double sided cars",
    "target": "sides = 'double'"
  },
  {
    "phrase": "3rd position",
    "target": "position = 3"
  },
  {
    "phrase": "eastbound",
    "target": "direction = 'east'"
  },
  {
    "phrase": "running west",
    "target": "direction = 'west'"
  },
  {
    "phrase": "open roof",
    "target": "roof = 'none'"
  },
  {
    "phrase": "3 cars",
    "target": "carsNum = 3"
  },
  {
    "phrase": "fully loaded",
    "target": "load_num = 3"
  },
  {
    "phrase": "double-sided",
    "target": "sides = 'double'"
  },
  {
    "phrase": "tail",
    "target": "carsposition = trailPosi"
  },
  {
    "phrase": "empty cars",
    "target": "load_num = 0"
  },
  {
    "phrase": "2nd car",
    "target": "position = 2"
  },
  {
    "phrase": "three-wheeled",
    "target": "wheels = 3"
  },
  {
    "phrase": "jagged roof",
    "target": "roof = 'jagged'"
  },
  {
    "phrase": "2 or less cars",
    "target": "trailPosi < = 2"
  },
  {
    "phrase": "which load shape has the highest number",
    "target": "MAX(load_shape)"
  },
  {
    "phrase": "head car",
    "target": "position = 1"
  },
  {
    "phrase": "movie look whos talking",
    "target": "title = 'Look Who's Talking'"
  },
  {
    "phrase": "longest screen time",
    "target": "max(screentime)"
  },
  {
    "phrase": "movie batman",
    "target": "title = 'Batman'"
  },
  {
    "phrase": "role of joker",
    "target": "character_name = 'Joker'"
  },
  {
    "phrase": "movie name",
    "target": "title"
  },
  {
    "phrase": "character dr. archibald moonlight graham",
    "target": "character_name = 'Dr. Archibald 'Moonlight' Graham'"
  },
  {
    "phrase": "starring tom cruise",
    "target": "name = 'Tom Cruise'"
  },
  {
    "phrase": "suggested by parental guidance",
    "target": "mpaa_rating = 'PG'"
  },
  {
    "phrase": "best quality",
    "target": "max(rating)"
  },
  {
    "phrase": "played by tom cruise",
    "target": "name = 'Tom Cruise'"
  },
  {
    "phrase": "movie born on the fourth of july",
    "target": "title = 'Born on the Fourth of July'"
  },
  {
    "phrase": "tallest",
    "target": "max(height_inches)"
  },
  {
    "phrase": "african american",
    "target": "ethnicity = 'African American'"
  },
  {
    "phrase": "most important character",
    "target": "max(screentime)"
  },
  {
    "phrase": "least important character",
    "target": "min(screentime)"
  },
  {
    "phrase": "biggest budget",
    "target": "max(Budget)"
  },
  {
    "phrase": "no.1 character in the credit list",
    "target": "creditOrder = '1'"
  },
  {
    "phrase": "highest rating",
    "target": "max(rating)"
  },
  {
    "phrase": "thriller movie",
    "target": "Genre = 'Thriller'"
  },
  {
    "phrase": "longest screentime",
    "target": "max(screentime)"
  },
  {
    "phrase": "highest networth",
    "target": "max(networth)"
  },
  {
    "phrase": "birthday",
    "target": "Date of Birth"
  },
  {
    "phrase": "sully",
    "target": "Character Name = 'Sully'"
  },
  {
    "phrase": "gabriel martin",
    "target": "Character Name = 'Gabriel Martin'"
  },
  {
    "phrase": "michael moscovitz",
    "target": "Character Name = 'Michael Moscovitz'"
  },
  {
    "phrase": "tall",
    "target": "Height (Inches)"
  },
  {
    "phrase": "lurch",
    "target": "Character Name = 'Lurch'"
  },
  {
    "phrase": "no.3 character",
    "target": "creditOrder = '3'"
  },
  {
    "phrase": "movie g.i. joe: the rise of cobra",
    "target": "Title = 'G.I. Joe: The Rise of Cobra'"
  },
  {
    "phrase": "no.2 character",
    "target": "creditOrder = '2'"
  },
  {
    "phrase": "movie american hustle",
    "target": "Title = 'American Hustle'"
  },
  {
    "phrase": "no.1 character",
    "target": "creditOrder = '1'"
  },
  {
    "phrase": "released on 2015/10/26",
    "target": "Release Date = '2015-10-26'"
  },
  {
    "phrase": "usa actors",
    "target": "Birth Country = 'USA'"
  },
  {
    "phrase": "movie mrs. doubtfire",
    "target": "Title = 'Mrs. Doubtfire'"
  },
  {
    "phrase": "movie dawn of the planet of the apes",
    "target": "Title = 'Dawn of the Planet of the Apes'"
  },
  {
    "phrase": "born after 1970/1/1",
    "target": "Date of Birth > '1970/1/1'"
  },
  {
    "phrase": "a budget of 15000000",
    "target": "Budget = 15000000"
  },
  {
    "phrase": "rating between 7 to 8",
    "target": "Rating BETWEEN 7 and 8"
  },
  {
    "phrase": "rated pg",
    "target": "MPAA Rating = 'PG'"
  },
  {
    "phrase": "released in june 1990",
    "target": "Release Date BETWEEN '1990-06-01' and '1990-06-30'"
  },
  {
    "phrase": "white",
    "target": "Ethnicity = 'White'"
  },
  {
    "phrase": "born in new york city",
    "target": "Birth City = 'New York City'"
  },
  {
    "phrase": "rating greater than 5",
    "target": "Rating > 5"
  },
  {
    "phrase": "romantic movies",
    "target": "Genre = 'Romance'"
  },
  {
    "phrase": "starred by john travolta",
    "target": "Name = 'John Travolta'"
  },
  {
    "phrase": "three men and a little lady",
    "target": "Title = 'Three Men and a Little Lady'"
  },
  {
    "phrase": "pg rated",
    "target": "MPAA Rating = 'PG'"
  },
  {
    "phrase": "highest net worth",
    "target": "max(NetWorth)"
  },
  {
    "phrase": "misery",
    "target": "Title = 'Misery'"
  },
  {
    "phrase": "height ranging from 60 to 70 inches",
    "target": "Height (Inches) BETWEEN 60 and 70"
  },
  {
    "phrase": "born in usa",
    "target": "Birth Country = 'USA'"
  },
  {
    "phrase": "ghost",
    "target": "Title = 'Ghost'"
  },
  {
    "phrase": "starred by leonardo dicaprio",
    "target": "Name = 'Leonardo Dicaprio'"
  },
  {
    "phrase": "die hard 2",
    "target": "Title = 'Die Hard 2'"
  },
  {
    "phrase": "height between 60 to 65",
    "target": "Height (Inches) BETWEEN 60 AND 65"
  },
  {
    "phrase": "african-american",
    "target": "Ethnicity = 'African American'"
  },
  {
    "phrase": "born on december 28 1954",
    "target": "Date of Birth = '1954-12-28'"
  },
  {
    "phrase": "actors name",
    "target": "Name"
  },
  {
    "phrase": "as don altobello",
    "target": "Character Name = 'Don Altobello'"
  },
  {
    "phrase": "drama movie",
    "target": "Genre = 'Drama'"
  },
  {
    "phrase": "comedy movie",
    "target": "Genre = 'Comedy'"
  },
  {
    "phrase": "rating lower than 7",
    "target": "Rating < 7"
  },
  {
    "phrase": "net worth greater than $375,000,000.00",
    "target": "NetWorth > '$375,000,000.00'"
  },
  {
    "phrase": "starred by jackie chan",
    "target": "Name = 'Jackie Chan'"
  },
  {
    "phrase": "rating greater than 7",
    "target": "Rating > 7"
  },
  {
    "phrase": "drama genre",
    "target": "Genre = 'Drama'"
  },
  {
    "phrase": "net worth greater than $400,000,000.00",
    "target": "NetWorth > '$400,000,000.00'"
  },
  {
    "phrase": "actress",
    "target": "Gender = 'Female'"
  },
  {
    "phrase": "born in sherman oaks",
    "target": "Birth City = 'Sherman Oaks'"
  },
  {
    "phrase": "movie bruce almighty",
    "target": "Title = 'Bruce Almighty'"
  },
  {
    "phrase": "height greater than the 50% of average height",
    "target": "Height (Inches) > multiply(avg(Height (Inches)), 0.5)"
  },
  {
    "phrase": "english is the language and",
    "target": "Lang = 'en'"
  },
  {
    "phrase": "reshared",
    "target": "Isreshare = 'TRUE'"
  },
  {
    "phrase": "seen by more than 1000 unique users",
    "target": "Reach > 1000"
  },
  {
    "phrase": "positive sentiment",
    "target": "Sentiment > 0"
  },
  {
    "phrase": "posted on thursday",
    "target": "Weekday = 'Thursday'"
  },
  {
    "phrase": "got the most like",
    "target": "Max(Likes)"
  },
  {
    "phrase": "post the most tweets",
    "target": "Max(Count(TweetID))"
  },
  {
    "phrase": "tweet with the most likes",
    "target": "Max(Likes)"
  },
  {
    "phrase": "positive tweets",
    "target": "Sentiment > 0"
  },
  {
    "phrase": "country posted more number of tweets",
    "target": "Country where Max(Count(TweetID))"
  },
  {
    "phrase": "over 1000 likes",
    "target": "Likes > 1000"
  },
  {
    "phrase": "male users",
    "target": "Gender = 'Male'"
  },
  {
    "phrase": "total tweets",
    "target": "Count(TweetID)"
  },
  {
    "phrase": "seen by the most number of unique users",
    "target": "Max(Reach)"
  },
  {
    "phrase": "male user",
    "target": "Gender = 'Male'"
  },
  {
    "phrase": "do not show their gender",
    "target": "Gender = 'Unknown'"
  },
  {
    "phrase": "code",
    "target": "StateCode"
  },
  {
    "phrase": "reshared tweet",
    "target": "IsReshare = 'TRUE'"
  },
  {
    "phrase": "reach number of 547851",
    "target": "Reach = 547851"
  },
  {
    "phrase": "positive tweet",
    "target": "Sentiment > 0"
  },
  {
    "phrase": "highest klout",
    "target": "Max(Klout)"
  },
  {
    "phrase": "female users",
    "target": "Gender = 'Female'"
  },
  {
    "phrase": "tweet got 535 retweets",
    "target": "RetweetCount = 535"
  },
  {
    "phrase": "most likes",
    "target": "Max(Likes)"
  },
  {
    "phrase": "number of tweets",
    "target": "Count(TweetID)"
  },
  {
    "phrase": "day of the week",
    "target": "Weekday"
  },
  {
    "phrase": "seen unique users",
    "target": "Reach"
  },
  {
    "phrase": "en is the language and",
    "target": "Lang = 'en'"
  },
  {
    "phrase": "unknown gender user",
    "target": "Gender = 'Unknown'"
  },
  {
    "phrase": "most tweet in en",
    "target": "Max(Count(text where Lang = 'en'))"
  },
  {
    "phrase": "retweet more than 30 times",
    "target": "RetweetCount > 30"
  },
  {
    "phrase": "reshare",
    "target": "IsReshare = 'TRUE'"
  },
  {
    "phrase": "country collected the most likes",
    "target": "Country where Max(Sum(Likes))"
  },
  {
    "phrase": "country with the most positive sentiment tweet",
    "target": "Country where Max(Count(Sentiment > 0))"
  },
  {
    "phrase": "average tweet in a week per user",
    "target": "Divide ( Divide(Count(TweetID), Count (UserID)), Divide(31, 7))"
  },
  {
    "phrase": "klout of over 50",
    "target": "Klout > 50"
  },
  {
    "phrase": "not in english",
    "target": "Lang <> en'"
  },
  {
    "phrase": "users with the most tweet",
    "target": "UserID where Max(Count (TweetID))"
  },
  {
    "phrase": "the most number of unique users seeing",
    "target": "Max(Reach)"
  },
  {
    "phrase": "over 100 likes",
    "target": "Likes > 100"
  },
  {
    "phrase": "reshare tweet",
    "target": "IsReshare = 'TRUE'"
  },
  {
    "phrase": "total number of tweet",
    "target": "Count (TweetID)"
  },
  {
    "phrase": "tweet got the most likes",
    "target": "Max(Likes)"
  },
  {
    "phrase": "french is the language and",
    "target": "Lang = 'fr'"
  },
  {
    "phrase": "tweet with positive sentiment",
    "target": "Sentiment > 0"
  },
  {
    "phrase": "positive sentiment tweet",
    "target": "Sentiment > 0"
  },
  {
    "phrase": "neutral sentiment",
    "target": "Sentiment = 0"
  },
  {
    "phrase": "tweet with most number of retweet post",
    "target": "Max(RetweetCount)"
  },
  {
    "phrase": "posted on 31st",
    "target": "Day = 31"
  },
  {
    "phrase": "city with most number of tweets",
    "target": "City where Max(Count(TweetID))"
  },
  {
    "phrase": "most number of likes",
    "target": "Max(Likes)"
  },
  {
    "phrase": "diff",
    "target": "difficulty"
  },
  {
    "phrase": "research assistant",
    "target": "the student who serves for research where the abbreviation is RA"
  },
  {
    "phrase": "the highest research capability",
    "target": "capability = 5"
  },
  {
    "phrase": "average salary",
    "target": "salary = 'med'"
  },
  {
    "phrase": "sat",
    "target": "student's satisfaction degree with the course"
  },
  {
    "phrase": "more satisfied",
    "target": "MAX(sat)"
  },
  {
    "phrase": "more than 3 research assistant",
    "target": "COUNT(student_id) > 3"
  },
  {
    "phrase": "prof_id",
    "target": "professor’s ID"
  },
  {
    "phrase": "3-credit course",
    "target": "credit = '3'"
  },
  {
    "phrase": "get an a",
    "target": "grade = 'A' for the course"
  },
  {
    "phrase": "professor with the lowest teaching ability",
    "target": "prof_id where teachability = '1'"
  },
  {
    "phrase": "professor advising more than 2 students",
    "target": "COUNT(student_id) > 2"
  },
  {
    "phrase": "higher teachability",
    "target": "MAX(teachingability)"
  },
  {
    "phrase": "research postgraduate student",
    "target": "type = 'RPG'"
  },
  {
    "phrase": "taught postgraduate student",
    "target": "type = 'TPG'"
  },
  {
    "phrase": "higher credit means more important in which most important",
    "target": "MAX(credit)"
  },
  {
    "phrase": "the most difficult course",
    "target": "MAX(diff)"
  },
  {
    "phrase": "the highest intelligence",
    "target": "MAX(intelligence)"
  },
  {
    "phrase": "the most popular professors",
    "target": "prof_id where MAX(popularity)"
  },
  {
    "phrase": "the easiest courses",
    "target": "diff = 1"
  },
  {
    "phrase": "student with the highest gpa",
    "target": "student_id where MAX(gpa)"
  },
  {
    "phrase": "lower intelligence",
    "target": "intelligence = 1"
  },
  {
    "phrase": "professor with the highest research ability",
    "target": "prof_id where MAX(capability)"
  },
  {
    "phrase": "high salary",
    "target": "salary = 'high'"
  },
  {
    "phrase": "the lowest research ability",
    "target": "MIN(capability)"
  },
  {
    "phrase": "professor’s id",
    "target": "prof_id"
  },
  {
    "phrase": "name the professor",
    "target": "full name which includes f_name and l_name"
  },
  {
    "phrase": "unpaid research assistant",
    "target": "salary = 'free'"
  },
  {
    "phrase": "difficulty",
    "target": "diff"
  },
  {
    "phrase": "most difficult course",
    "target": "MAX(diff)"
  },
  {
    "phrase": "graduated universities of the professors",
    "target": "graduate_from"
  },
  {
    "phrase": "course",
    "target": "name"
  },
  {
    "phrase": "satisfaction",
    "target": "sat"
  },
  {
    "phrase": "highest satisfaction",
    "target": "MAX(sat)"
  },
  {
    "phrase": "grade a",
    "target": "gpa = 4"
  },
  {
    "phrase": "grade b",
    "target": "gpa = 3"
  },
  {
    "phrase": "grade c",
    "target": "gpa = 2"
  },
  {
    "phrase": "grade d",
    "target": "gpa = 1"
  },
  {
    "phrase": "undergraduate students",
    "target": "type = 'UG'"
  },
  {
    "phrase": "gpa of 3.7 and above",
    "target": "gpa > 3.7"
  },
  {
    "phrase": "highest capability",
    "target": "MAX(capability)"
  },
  {
    "phrase": "highest salary",
    "target": "salary = 'high'"
  },
  {
    "phrase": "highest teaching ability",
    "target": "MAX(teachingability)"
  },
  {
    "phrase": "difficulty of a course",
    "target": "diff"
  },
  {
    "phrase": "gpa of 3.1 to 3.7",
    "target": "gpa BETWEEN 3.1 AND 3.7"
  },
  {
    "phrase": "students last name",
    "target": "l_name"
  },
  {
    "phrase": "gpa higher than 3",
    "target": "gpa > 3"
  },
  {
    "phrase": "research postgraduate students",
    "target": "type = 'RPG'"
  },
  {
    "phrase": "intelligence level of 4 and above",
    "target": "intelligence > = 4"
  },
  {
    "phrase": "difficulty of the course",
    "target": "diff"
  },
  {
    "phrase": "research capability",
    "target": "capability"
  },
  {
    "phrase": "capability on research",
    "target": "capability"
  },
  {
    "phrase": "low salary",
    "target": "salary = 'low'"
  },
  {
    "phrase": "most important",
    "target": "MAX(credit)"
  },
  {
    "phrase": "most difficult",
    "target": "MAX(diff)"
  },
  {
    "phrase": "most popular professor",
    "target": "MAX(popularity)"
  },
  {
    "phrase": "good student",
    "target": "grade = 'B'"
  },
  {
    "phrase": "above average-capability",
    "target": "capability > AVG(capability)"
  },
  {
    "phrase": "hardest course",
    "target": "MAX(diff)"
  },
  {
    "phrase": "easiest course",
    "target": "MIN(diff)"
  },
  {
    "phrase": "failed",
    "target": "grade IS NULL"
  },
  {
    "phrase": "high salaries",
    "target": "salary = 'High'"
  },
  {
    "phrase": "most number of students",
    "target": "MAX(COUNT(student_id))"
  },
  {
    "phrase": "got an a",
    "target": "grade = 'A'"
  },
  {
    "phrase": "no salary",
    "target": "salary = 'free'"
  },
  {
    "phrase": "university from which the professor graduated",
    "target": "graduate_from"
  },
  {
    "phrase": "more than average teaching ability",
    "target": "teachingability > AVG(teachingability)"
  },
  {
    "phrase": "email address of the professor",
    "target": "email"
  },
  {
    "phrase": "advises two or more students",
    "target": "COUNT(student_id) > = 2"
  },
  {
    "phrase": "highly satisfied",
    "target": "MAX(sat)"
  },
  {
    "phrase": "first name refers of students",
    "target": "f_name"
  },
  {
    "phrase": "last name of students",
    "target": "l_name"
  },
  {
    "phrase": "highest gpa",
    "target": "MAX(gpa)"
  },
  {
    "phrase": "highest teachability",
    "target": "MAX(teachability)"
  },
  {
    "phrase": "salary range",
    "target": "salary"
  },
  {
    "phrase": "difficulty of 3",
    "target": "diff = 3"
  },
  {
    "phrase": "students first name",
    "target": "f_name"
  },
  {
    "phrase": "got a c",
    "target": "grade = 'C'"
  },
  {
    "phrase": "name of the course",
    "target": "name"
  },
  {
    "phrase": "students",
    "target": "advisedBy.p_id"
  },
  {
    "phrase": "advisor",
    "target": "p_id_dummy"
  },
  {
    "phrase": "professors",
    "target": "taughtBy.p_id"
  },
  {
    "phrase": "course id 18",
    "target": "taughtBy.course_id"
  },
  {
    "phrase": "professional or master/graduate courses",
    "target": "courseLevel = 'Level_500'"
  },
  {
    "phrase": "basic or medium undergraduate courses",
    "target": "courseLevel = 'Level_300'"
  },
  {
    "phrase": "courses",
    "target": "course.course_id"
  },
  {
    "phrase": "id of all professors",
    "target": "person.p_id where professor = 1"
  },
  {
    "phrase": "not faculty member",
    "target": "hasPosition = 0"
  },
  {
    "phrase": "id of professors",
    "target": "taughtBy.p_id"
  },
  {
    "phrase": "high-level or harder undergraduate course",
    "target": "courseLevel = 'Level_400'"
  },
  {
    "phrase": "advisors",
    "target": "p_id_dummy and taughtBy.p_id"
  },
  {
    "phrase": "student with id 376",
    "target": "advisedBy.p_id = 376"
  },
  {
    "phrase": "students in year 3 of the program",
    "target": "yearsInProgram = 'Year_3'"
  },
  {
    "phrase": "professor id 297",
    "target": "taughtBy.p_id = 297"
  },
  {
    "phrase": "course 165",
    "target": "course_id = 165"
  },
  {
    "phrase": "advisor with id 5",
    "target": "p_id_dummy = 5"
  },
  {
    "phrase": "professors who are faculty employees",
    "target": "professor = 1"
  },
  {
    "phrase": "faculty employees",
    "target": "hasPosition = 'Faculty_eme'"
  },
  {
    "phrase": "id of advisor",
    "target": "p_id_dummy"
  },
  {
    "phrase": "student id 80",
    "target": "advisedBy.p_id = 80"
  },
  {
    "phrase": "level of courses",
    "target": "courseLevel"
  },
  {
    "phrase": "harder undergraduate course",
    "target": "courseLevel = 'Level_400'"
  },
  {
    "phrase": "master/graduate courses",
    "target": "courseLevel = 'Level_500'"
  },
  {
    "phrase": "12th years of program",
    "target": "yearsInProgram = 'Year_12'"
  },
  {
    "phrase": "most number of professors",
    "target": "max(count(taughtBy.p_id))"
  },
  {
    "phrase": "level of the course",
    "target": "courseLevel"
  },
  {
    "phrase": "basic and medium undergraduate courses",
    "target": "courseLevel = 'Level_300' and courses refers to course.course_id"
  },
  {
    "phrase": "people",
    "target": "taughtBy.p_id"
  },
  {
    "phrase": "course no.11",
    "target": "course_id = 11"
  },
  {
    "phrase": "teachers",
    "target": "taughtBy.p_id"
  },
  {
    "phrase": "course no.16",
    "target": "course_id = 16"
  },
  {
    "phrase": "course no.18",
    "target": "course_id = 18"
  },
  {
    "phrase": "have advised more than 4 others",
    "target": "count(advisedBy.p_id) > 4"
  },
  {
    "phrase": "professor",
    "target": "professor = 1"
  },
  {
    "phrase": "basic or medium undergraduate course",
    "target": "courseLevel = 'Level_300'"
  },
  {
    "phrase": "teacher",
    "target": "taughtBy.p_id"
  },
  {
    "phrase": "course no.9",
    "target": "taughtBy.course_id = 9"
  },
  {
    "phrase": "faculty member",
    "target": "hasPosition ! = 0"
  },
  {
    "phrase": "levels of the all courses",
    "target": "courseLevel"
  },
  {
    "phrase": "teacher no.79",
    "target": "taughtBy.p_id = 79"
  },
  {
    "phrase": "ids of the advisors",
    "target": "p_id_dummy"
  },
  {
    "phrase": "in the 5th year of their program",
    "target": "yearsInProgram = 'Year_5'"
  },
  {
    "phrase": "courses that are basic or medium undergraduate courses",
    "target": "courseLevel = 'Level_300'"
  },
  {
    "phrase": "student no.6",
    "target": "advisedBy.p_id = 6"
  },
  {
    "phrase": "ids of the courses",
    "target": "taughtBy.course_id"
  },
  {
    "phrase": "course with most number of teachers",
    "target": "course_id = max(count(taughtBy.p_id))"
  },
  {
    "phrase": "ids of the professors",
    "target": "taughtBy.p_id and professor = 1"
  },
  {
    "phrase": "teaches more than 3 courses",
    "target": "count(course_id) > 3"
  },
  {
    "phrase": "teaches the most courses",
    "target": "max(count(course_id))"
  },
  {
    "phrase": "3rd year of their program",
    "target": "yearsInProgram = 'Year_3'"
  },
  {
    "phrase": "high-level undergraduate course",
    "target": "courseLevel = 'Level_400'"
  },
  {
    "phrase": "person ids",
    "target": "taughtBy.p_id"
  },
  {
    "phrase": "course id of 18",
    "target": "taughtBy.course_id = 18"
  },
  {
    "phrase": "position status",
    "target": "hasPosition"
  },
  {
    "phrase": "ids of professor",
    "target": "p_id_dummy"
  },
  {
    "phrase": "student id 303",
    "target": "advisedBy.p_id = 303"
  },
  {
    "phrase": "affiliated professors in faculty",
    "target": "professor = 1 and hasPosition = 'Faculty_aff'"
  },
  {
    "phrase": "student",
    "target": "advisedBy.p_id"
  },
  {
    "phrase": "most number in advisor",
    "target": "max(count(p_id_dummy))"
  },
  {
    "phrase": "advised student ids",
    "target": "person.p_id"
  },
  {
    "phrase": "ids of employing professor in faculty",
    "target": "p_id_dummy and hasPosition = 'Faculty_eme'"
  },
  {
    "phrase": "course ids and levels",
    "target": "course.course_id and courseLevel"
  },
  {
    "phrase": "person ids from 40 to 50",
    "target": "taughtBy.p_id between 40 and 50"
  },
  {
    "phrase": "course id of 147",
    "target": "course.course_id = 147"
  },
  {
    "phrase": "person id",
    "target": "person.p_id"
  },
  {
    "phrase": "faculty professor",
    "target": "professor = 1 and hasPosition ! = 0"
  },
  {
    "phrase": "professor id",
    "target": "person.p_id when professor = 1"
  },
  {
    "phrase": "position in faculty",
    "target": "hasPosition"
  },
  {
    "phrase": "less than 10 in id",
    "target": "course.course_id < 10"
  },
  {
    "phrase": "course id from 121 to 130 of basic undergraduate courses",
    "target": "courseLevel = 'Level_300' and course.course_id between 121 and 130"
  },
  {
    "phrase": "advisor ids",
    "target": "p_id_dummy and person.p_id where professor = 1"
  },
  {
    "phrase": "eighth year of program",
    "target": "yearsInprogram = 'Year_8'"
  },
  {
    "phrase": "position status in faculty of those professors",
    "target": "hasPosition"
  },
  {
    "phrase": "professor ids",
    "target": "taughtBy.p_id"
  },
  {
    "phrase": "master course",
    "target": "courseLevel = 'Level_500'"
  },
  {
    "phrase": "advisor 415",
    "target": "p_id_dummy = 415"
  },
  {
    "phrase": "non-faculty members",
    "target": "hasPosition = 0"
  },
  {
    "phrase": "are not undergoing the phase of qualifications",
    "target": "inPhase = 0"
  },
  {
    "phrase": "least amount of courses",
    "target": "min(count(course_id))"
  },
  {
    "phrase": "advisor 5",
    "target": "p_id_dummy = 5"
  },
  {
    "phrase": "are in the 5th year",
    "target": "yearsInProgram = 'Year_5'"
  },
  {
    "phrase": "highest number of professional or master/graduate courses",
    "target": "max(count(taughtBy.course_id)) where courseLevel = 'Level_500'"
  },
  {
    "phrase": "faculty affiliated professor",
    "target": "professor = 1 and hasPosition = 'Faculty_aff'"
  },
  {
    "phrase": "professional or master/undergraduate courses",
    "target": "courseLevel = 'Level_500'"
  },
  {
    "phrase": "students in 1st year",
    "target": "student = 1 and yearsInProgram = 'Year_1'"
  },
  {
    "phrase": "high-level or harder undergraduate courses",
    "target": "courseLevel = 'Level_400'"
  },
  {
    "phrase": "no more than two",
    "target": "count(taughtBy.course_id) < = 2"
  },
  {
    "phrase": "faculty employee professors",
    "target": "hasPosition = 'Faculty_eme' and professor = 1"
  },
  {
    "phrase": "professors unique identifying number",
    "target": "person.p_id"
  },
  {
    "phrase": "position in the faculty",
    "target": "hasPosition"
  },
  {
    "phrase": "teaches the highest number of courses",
    "target": "max(count(taughtBy.course_id))"
  },
  {
    "phrase": "more than 2 advisors",
    "target": "count(p_id_dummy) > 2"
  },
  {
    "phrase": "undergoing the phase of pre-qualification",
    "target": "inPhase = 'Pre-Quals'"
  },
  {
    "phrase": "have advisors",
    "target": "advisedBy.p_id"
  },
  {
    "phrase": "more than 4 people",
    "target": "count(taughtBy.p_id) > 4"
  },
  {
    "phrase": "professional courses",
    "target": "courseLevel = 'Level_500'"
  },
  {
    "phrase": "course id",
    "target": "course.course_id"
  },
  {
    "phrase": "year 1 and year 2 students",
    "target": "yearsInProgram = 'Year_1' and yearsInProgram = 'Year_2' and student = 1"
  },
  {
    "phrase": "member of faculty",
    "target": "hasPosition <> 0"
  },
  {
    "phrase": "most courses",
    "target": "max(taughtBy.p_id)"
  },
  {
    "phrase": "position",
    "target": "hasPosition"
  },
  {
    "phrase": "is not a faculty member",
    "target": "hasPosition = 0"
  },
  {
    "phrase": "member of the faculty",
    "target": "hasPosition <> 0, most courses refers to max(count(course.course_id))"
  },
  {
    "phrase": "oldest user",
    "target": "MAX(age)"
  },
  {
    "phrase": "coordinate 97,40",
    "target": "longitude = 97 AND latitude = 40"
  },
  {
    "phrase": "age group",
    "target": "group"
  },
  {
    "phrase": "over the age of 50",
    "target": "age > 50"
  },
  {
    "phrase": "active users",
    "target": "is_active = 1"
  },
  {
    "phrase": "youngest user",
    "target": "MIN(age)"
  },
  {
    "phrase": "most users belong to",
    "target": "MAX(COUNT(app_id))"
  },
  {
    "phrase": "name of category",
    "target": "category"
  },
  {
    "phrase": "model of the device",
    "target": "device_model"
  },
  {
    "phrase": "active",
    "target": "is_active = 1"
  },
  {
    "phrase": "on 5/1/2016",
    "target": "timestamp LIKE '2016-05-01%'"
  },
  {
    "phrase": "zenfone 5",
    "target": "device_model = 'ZenFone 5'"
  },
  {
    "phrase": "active user",
    "target": "is_active = 1"
  },
  {
    "phrase": "on 5/6/2016",
    "target": "timestamp LIKE '2016-05-06%'"
  },
  {
    "phrase": "coordinates 121, 31",
    "target": "longitude = 121 AND latitude = 31"
  },
  {
    "phrase": "most common device model",
    "target": "MAX(COUNT(device_id))"
  },
  {
    "phrase": "between the ages 27 to 28",
    "target": "group = 'F27-28'"
  },
  {
    "phrase": "oldest event",
    "target": "MIN(timestamp)"
  },
  {
    "phrase": "majority of vivo phone users",
    "target": "MAX(COUNT(phone_brand = 'vivo'))"
  },
  {
    "phrase": "highest number of users",
    "target": "MAX(COUNT(app_id))"
  },
  {
    "phrase": "on 8th may, 2016",
    "target": "`timestamp` LIKE '2016-05-08%'"
  },
  {
    "phrase": "app user ids",
    "target": "app_id"
  },
  {
    "phrase": "on 30th april, 2016",
    "target": "`timestamp` LIKE '2016-04-30%'"
  },
  {
    "phrase": "vivo xplay3s model",
    "target": "phone_brand = 'vivo' AND device_model = 'Xplay3S'"
  },
  {
    "phrase": "27-28 age group",
    "target": "`group` = 'F27-28'"
  },
  {
    "phrase": "models",
    "target": "device_model"
  },
  {
    "phrase": "on 5th may, 2016",
    "target": "timestamp LIKE '2016-05-05%'"
  },
  {
    "phrase": "coordinates of (112,44)",
    "target": "longitude = 112 AND latitude = 44"
  },
  {
    "phrase": "time",
    "target": "timestamp"
  },
  {
    "phrase": "88-years-old",
    "target": "age = 88"
  },
  {
    "phrase": "on 4th may, 2016",
    "target": "timestamp LIKE '2016-05-04%'"
  },
  {
    "phrase": "coordinates of (-102,38)",
    "target": "longitude = -102, latitude = 38"
  },
  {
    "phrase": "coordinates of (80,44)",
    "target": "longitude = 80 AND latitude = 44"
  },
  {
    "phrase": "htc butterfly",
    "target": "phone_brand = 'HTC' AND device_model = 'Butterfly'"
  },
  {
    "phrase": "lg l70",
    "target": "phone_brand = 'LG' AND device_model = 'L70'"
  },
  {
    "phrase": "lg brand",
    "target": "phone_brand = 'LG'"
  },
  {
    "phrase": "nexus 5 model",
    "target": "device_model = 'Nexus 5'"
  },
  {
    "phrase": "not active",
    "target": "is_active = 0"
  },
  {
    "phrase": "event no.",
    "target": "event_id"
  },
  {
    "phrase": "device no.",
    "target": "device_id"
  },
  {
    "phrase": "oldest device user",
    "target": "MAX(age)"
  },
  {
    "phrase": "under 30",
    "target": "age < 30"
  },
  {
    "phrase": "galaxy note 2",
    "target": "device_model = 'Galaxy Note 2'"
  },
  {
    "phrase": "user group where most of the users belong",
    "target": "MAX(COUNT(group))"
  },
  {
    "phrase": "vivo device",
    "target": "phone_brand = 'vivo'"
  },
  {
    "phrase": "app no.",
    "target": "app_id"
  },
  {
    "phrase": "inactive",
    "target": "is_active = 0"
  },
  {
    "phrase": "earliest time",
    "target": "MIN(timestamp)"
  },
  {
    "phrase": "ids of the events",
    "target": "event_id"
  },
  {
    "phrase": "vivo devices",
    "target": "phone_brand = 'vivo'"
  },
  {
    "phrase": "in the year 2016",
    "target": "year(timestamp) = 2016"
  },
  {
    "phrase": "most app users",
    "target": "MAX(COUNT(app_id))"
  },
  {
    "phrase": "brand of the device",
    "target": "phone_brand"
  },
  {
    "phrase": "user group m23-26",
    "target": "group = 'M23-26'"
  },
  {
    "phrase": "m23-26 user group",
    "target": "group = 'M23-26'"
  },
  {
    "phrase": "vivo phone",
    "target": "phone_brand = 'vivo'"
  },
  {
    "phrase": "age group of 27 to 28",
    "target": "`group` = 'F27-28'"
  },
  {
    "phrase": "installed",
    "target": "is_installed = 1"
  },
  {
    "phrase": "phone models",
    "target": "device_model"
  },
  {
    "phrase": "oppo brand",
    "target": "phone_brand = 'OPPO'"
  },
  {
    "phrase": "over the age of 39",
    "target": "group = 'M39+'"
  },
  {
    "phrase": "install",
    "target": "is_installed = 1"
  },
  {
    "phrase": "lowest number of users",
    "target": "MIN(COUNT(label_id))"
  },
  {
    "phrase": "galaxy ace plus",
    "target": "device_model = 'Galaxy Ace Plus'"
  },
  {
    "phrase": "most oppo users",
    "target": "MAX(COUNT(phone_brand = 'OPPO'))"
  },
  {
    "phrase": "oppo users",
    "target": "phone_brand = 'OPPO'"
  },
  {
    "phrase": "device models that are commonly used",
    "target": "MAX(COUNT(device_model))"
  },
  {
    "phrase": "80s japanese comic",
    "target": "category = '80s Japanese comic'"
  },
  {
    "phrase": "90s japanese comic",
    "target": "category = '80s Japanese comic'"
  },
  {
    "phrase": "r815t",
    "target": "device_id = 'R815T'"
  },
  {
    "phrase": "on 2016/5/6",
    "target": "timestamp = '2016/5/6 XX:XX:XX'"
  },
  {
    "phrase": "at 23:55:16 on 2016/5/7",
    "target": "timestamp = '2016/5/7 23:55:16'"
  },
  {
    "phrase": "location coordinate (113, 28)",
    "target": "longitude = '113' AND latitude = '28'"
  },
  {
    "phrase": "game-fishing",
    "target": "category = 'game-Fishing'"
  },
  {
    "phrase": "魅蓝note 2",
    "target": "device_model = '魅蓝Note 2'"
  },
  {
    "phrase": "30-year-old",
    "target": "age = '30'"
  },
  {
    "phrase": "on 2016/5/2",
    "target": "timestamp = '2016/5/2 XX:XX:XX'"
  },
  {
    "phrase": "at 23:33:34 on 2016/5/6",
    "target": "timestamp = '2016/5/6 23:33:34'"
  },
  {
    "phrase": "e派 brand",
    "target": "phone_brand = 'E派'"
  },
  {
    "phrase": "on 2016/5/7",
    "target": "timestamp = '2016/5/7 XX:XX:XX'"
  },
  {
    "phrase": "at 14:09:49 on 2016/5/6",
    "target": "timestamp = '2016/5/6 14:09:49'"
  },
  {
    "phrase": "location coordinate(116, 40)",
    "target": "longitude = '116' AND latitude = '40'"
  },
  {
    "phrase": "at 7:50:28 on 2016/5/2",
    "target": "timestamp = '2016/5/2 7:50:28'"
  },
  {
    "phrase": "at 7:41:03 on 2016/5/2",
    "target": "timestamp = '2016/5/2 7:41:03'"
  },
  {
    "phrase": "brand vivo",
    "target": "phone_brand = 'vivo'"
  },
  {
    "phrase": "brand lg",
    "target": "phone_brand = 'LG'"
  },
  {
    "phrase": "id of the device",
    "target": "device_id"
  },
  {
    "phrase": "over 30",
    "target": "age > 30"
  },
  {
    "phrase": "on 2016/5/1 at 0:55:25",
    "target": "timestamp = '2016-05-01 00:55:25'"
  },
  {
    "phrase": "models of the devices",
    "target": "device_model"
  },
  {
    "phrase": "app user id",
    "target": "app_id"
  },
  {
    "phrase": "most female users",
    "target": "MAX(COUNT(gender = 'F'))"
  },
  {
    "phrase": "location coordinates (121, 31)",
    "target": "longitude = 121 AND latitude = 31"
  },
  {
    "phrase": "on 2016/5/1",
    "target": "timestamp = '2016-05-01'"
  },
  {
    "phrase": "more app users",
    "target": "SUBTRACT(IF(SUM(category = 'Securities'), SUM(category = 'Finance')) > 0,'Securities','Finance') as more"
  },
  {
    "phrase": "category names",
    "target": "category"
  },
  {
    "phrase": "start with the word game",
    "target": "category like 'game%'"
  },
  {
    "phrase": "coordinates of (80,37)",
    "target": "longitude = 80 and latitude = 37"
  },
  {
    "phrase": "times of the events",
    "target": "timestamp"
  },
  {
    "phrase": "oppo",
    "target": "phone_brand = 'OPPO'"
  },
  {
    "phrase": "around 12 am on 1st may, 2016",
    "target": "timestamp is '2016-05-01'"
  },
  {
    "phrase": "vivo x5pro model",
    "target": "phone_brand = 'vivo' AND device_model = 'X5Pro'"
  },
  {
    "phrase": "zuk z1",
    "target": "phone_brand = 'ZUK' AND device_model = 'Z1'"
  },
  {
    "phrase": "under 23",
    "target": "`group` = 'F23-'"
  },
  {
    "phrase": "under 10 years of age",
    "target": "age < 10"
  },
  {
    "phrase": "htc",
    "target": "phone_brand = 'HTC'"
  },
  {
    "phrase": "over 80",
    "target": "age > 80"
  },
  {
    "phrase": "model",
    "target": "device_model"
  },
  {
    "phrase": "more events",
    "target": "MAX(COUNT(event_id))"
  },
  {
    "phrase": "device",
    "target": "device_id"
  },
  {
    "phrase": "labels",
    "target": "label_id"
  },
  {
    "phrase": "under 50 years old",
    "target": "age < 50"
  },
  {
    "phrase": "label that represented the behavior category",
    "target": "label_id"
  },
  {
    "phrase": "group of age",
    "target": "group"
  },
  {
    "phrase": "above 20",
    "target": "age > 20"
  },
  {
    "phrase": "under 50 and above 20",
    "target": "age BTWEEEN 20 AND 50"
  },
  {
    "phrase": "sugar",
    "target": "phone_brand = 'SUGAR'"
  },
  {
    "phrase": "above 20 years old",
    "target": "age > 20"
  },
  {
    "phrase": "htc brand",
    "target": "phone_brand = 'HTC'"
  },
  {
    "phrase": "activated",
    "target": "is_active = 1"
  },
  {
    "phrase": "labeled 7",
    "target": "label_id = 7"
  },
  {
    "phrase": "age range of 29 to 31 years",
    "target": "age between 29 and 31"
  },
  {
    "phrase": "most events",
    "target": "MAX(COUNT(event_id))"
  },
  {
    "phrase": "40-year-old",
    "target": "age = 40"
  },
  {
    "phrase": "brand of phone",
    "target": "phone_brand"
  },
  {
    "phrase": "most applications are installed",
    "target": "MAX(COUNT(is_installed = 1))"
  },
  {
    "phrase": "men",
    "target": "gender = 'M'"
  },
  {
    "phrase": "under the age of 23",
    "target": "age < 23"
  },
  {
    "phrase": "gender that logged in the most",
    "target": "MAX(COUNT(gender))"
  },
  {
    "phrase": "first 10 days of may 2016",
    "target": "timestamp BETWEEN '2016-05-01 00:00:00' AND '2016-05-10 23:59:59'"
  },
  {
    "phrase": "age group using sm-t2558 model phones the most",
    "target": "MAX(COUNT(group WHERE device_model = 'SM-T2558'))"
  },
  {
    "phrase": "sm-t2558 model phones",
    "target": "device_model = 'SM-T2558'"
  },
  {
    "phrase": "do not have htc one m8 eye phones",
    "target": "phone_brand ! = 'HTC' AND device_model ! = 'One M8 Eye'"
  },
  {
    "phrase": "under 30 years old",
    "target": "age < 30"
  },
  {
    "phrase": "not installed",
    "target": "is_installed = 0"
  },
  {
    "phrase": "on the 1st of may 2016",
    "target": "timestamp like '2016-05-01%'"
  },
  {
    "phrase": "device number",
    "target": "device_id"
  },
  {
    "phrase": "can be location",
    "target": "latitude ! = 0 and longitude ! = 0"
  },
  {
    "phrase": "unable to be location",
    "target": "latitude = 0 and longitude = 0"
  },
  {
    "phrase": "app categories",
    "target": "category"
  },
  {
    "phrase": "related to games",
    "target": "category like '%game%'"
  },
  {
    "phrase": "event number",
    "target": "event_id = 6"
  },
  {
    "phrase": "do not use",
    "target": "is_active = 0"
  },
  {
    "phrase": "behavior category",
    "target": "category"
  },
  {
    "phrase": "number",
    "target": "app_id"
  },
  {
    "phrase": "user number",
    "target": "app_id"
  },
  {
    "phrase": "behavior categories",
    "target": "category"
  },
  {
    "phrase": "lg nexus 4",
    "target": "phone_brand = 'LG' AND device_model = 'Nexus 4'"
  },
  {
    "phrase": "htc desire 826",
    "target": "phone_brand = 'HTC' AND device_model = 'Desire 826'"
  },
  {
    "phrase": "on the 3rd of may 2016",
    "target": "timestamp = '2016-05-03%'"
  },
  {
    "phrase": "oppo devices",
    "target": "phone_brand = 'OPPO'"
  },
  {
    "phrase": "most common age group",
    "target": "MAX(COUNT(`group`))"
  },
  {
    "phrase": "aged 24 to 26",
    "target": "`group` = 'F24-26'"
  },
  {
    "phrase": "galaxy note 3",
    "target": "device_model = 'Galaxy Note 3'"
  },
  {
    "phrase": "devices brands",
    "target": "phone_brand"
  },
  {
    "phrase": "on 5/7/2016 at 6:03:22 am",
    "target": "timestamp = '2016-05-07 06:03:22'"
  },
  {
    "phrase": "brand",
    "target": "phone_brand"
  },
  {
    "phrase": "brand that is most common",
    "target": "MAX(COUNT(phone_brand))"
  },
  {
    "phrase": "twenties",
    "target": "age BETWEEN 20 AND 30"
  },
  {
    "phrase": "no information",
    "target": "gender = NULL AND age = NULL AND `group` = NULL"
  },
  {
    "phrase": "episode refuge: part 1",
    "target": "title = 'Refuge: Part 1'"
  },
  {
    "phrase": "keyword laundering money",
    "target": "keyword = 'laundering money'"
  },
  {
    "phrase": "a rating of over 8",
    "target": "rating > 8"
  },
  {
    "phrase": "10-star vote",
    "target": "stars = 10"
  },
  {
    "phrase": "titled cherished",
    "target": "title = 'Cherished'"
  },
  {
    "phrase": "the most",
    "target": "max(votes)"
  },
  {
    "phrase": "10-star",
    "target": "stars = 10"
  },
  {
    "phrase": "credited",
    "target": "credited = 'true'"
  },
  {
    "phrase": "did not show up in the on-screen credits",
    "target": "credited = ''"
  },
  {
    "phrase": "who",
    "target": "name"
  },
  {
    "phrase": "as technical advisor",
    "target": "role = 'technical advisor'"
  },
  {
    "phrase": "episode tt0629204",
    "target": "episode_id = 'tt0629204'"
  },
  {
    "phrase": "not credited",
    "target": "credited = ''"
  },
  {
    "phrase": "episode disciple",
    "target": "title = 'Disciple'"
  },
  {
    "phrase": "law and order",
    "target": "series = 'Law and Order'"
  },
  {
    "phrase": "included in the credit",
    "target": "credited = 'true'"
  },
  {
    "phrase": "description of what happened",
    "target": "summary"
  },
  {
    "phrase": "award no.296",
    "target": "award_id = '296'"
  },
  {
    "phrase": "the most votes",
    "target": "max(votes)"
  },
  {
    "phrase": "award no.313",
    "target": "award_id = '313'"
  },
  {
    "phrase": "9-star vote",
    "target": "stars = '9'"
  },
  {
    "phrase": "episode sideshow",
    "target": "title = 'Sideshow'"
  },
  {
    "phrase": "refuge: part 1 episode",
    "target": "title = 'Refuge: Part 1'"
  },
  {
    "phrase": "shield episode",
    "target": "title = 'Shield'"
  },
  {
    "phrase": "appeared in the credit",
    "target": "credited = 'TRUE'"
  },
  {
    "phrase": "from the 185th to the 193rd episode",
    "target": "number_in_series between 185 and 193"
  },
  {
    "phrase": "cast",
    "target": "category = 'Cast'"
  },
  {
    "phrase": "episode tt0629391",
    "target": "episode_id = 'tt0629391'"
  },
  {
    "phrase": "won",
    "target": "result = 'Winner'"
  },
  {
    "phrase": "at least 3 awards",
    "target": "count(result) > 3"
  },
  {
    "phrase": "script supervisor",
    "target": "role = 'script supervisor'"
  },
  {
    "phrase": "been nominated",
    "target": "result = 'Nominee'"
  },
  {
    "phrase": "the tallest",
    "target": "max(height_meters)"
  },
  {
    "phrase": "camera operator",
    "target": "role = 'camera operator'"
  },
  {
    "phrase": "born in canada",
    "target": "birth_country = 'Canada'"
  },
  {
    "phrase": "in 1999",
    "target": "year = 1999"
  },
  {
    "phrase": "the true north episode",
    "target": "title = 'True North'"
  },
  {
    "phrase": "1-star",
    "target": "stars = 1"
  },
  {
    "phrase": "the highest number of keywords",
    "target": "max(count(keyword))"
  },
  {
    "phrase": "aired in 1998",
    "target": "air_date like '1998%'"
  },
  {
    "phrase": "international monitor awards",
    "target": "organization = 'International Monitor Awards'"
  },
  {
    "phrase": "titled agony",
    "target": "title = 'Agony'"
  },
  {
    "phrase": "win an award",
    "target": "result = 'Winner'"
  },
  {
    "phrase": "the 9th season",
    "target": "season = 9"
  },
  {
    "phrase": "the 2nd-highest number of votes",
    "target": "second max(votes)"
  },
  {
    "phrase": "the agony",
    "target": "title = 'Agony'"
  },
  {
    "phrase": "win",
    "target": "result = 'Winner'"
  },
  {
    "phrase": "narrator",
    "target": "role = 'Narrator'"
  },
  {
    "phrase": "the flight episode",
    "target": "title = 'Flight'"
  },
  {
    "phrase": "the most awards",
    "target": "max(count(award_id))"
  },
  {
    "phrase": "stunt coordinator",
    "target": "role = 'stunt coordinator'"
  },
  {
    "phrase": "the admissions episode",
    "target": "title = 'Admissions'"
  },
  {
    "phrase": "the highest number of crews",
    "target": "max(count(person_id))"
  },
  {
    "phrase": "in the art department",
    "target": "category = 'Art Department'"
  },
  {
    "phrase": "no less than 30 votes",
    "target": "votes > = 30"
  },
  {
    "phrase": "10-star rating",
    "target": "stars = 10"
  },
  {
    "phrase": "the youngest person",
    "target": "max(birthdate)"
  },
  {
    "phrase": "a clerk role",
    "target": "role = 'Clerk'"
  },
  {
    "phrase": "did not enjoy",
    "target": "stars = 1"
  },
  {
    "phrase": "the finale episode",
    "target": "episode = 24"
  },
  {
    "phrase": "cast member",
    "target": "category = 'Cast'"
  },
  {
    "phrase": "appear the most",
    "target": "max(count(person_id))"
  },
  {
    "phrase": "episode",
    "target": "award"
  },
  {
    "phrase": "the primetime emmy awards",
    "target": "award_category like 'Primetime Emmy'"
  },
  {
    "phrase": "have not won any award",
    "target": "Result = 'Nominee'"
  },
  {
    "phrase": "have not been credited",
    "target": "credited = ''"
  },
  {
    "phrase": "worst rated",
    "target": "min(rating)"
  },
  {
    "phrase": "full place of birth",
    "target": "birth_place, birth_region"
  },
  {
    "phrase": "rene chenevert balcer",
    "target": "birth_name = 'Rene Chenevert Balcer'"
  },
  {
    "phrase": "born in the usa",
    "target": "birth_country = 'USA'"
  },
  {
    "phrase": "least enjoyed",
    "target": "stars = 1"
  },
  {
    "phrase": "won an award",
    "target": "result = 'Winner'"
  },
  {
    "phrase": "role as director",
    "target": "role = 'director'"
  },
  {
    "phrase": "the episode titled juvenile",
    "target": "title = 'Juvenile'"
  },
  {
    "phrase": "which episode",
    "target": "title"
  },
  {
    "phrase": "titled dwb",
    "target": "title = 'DWB'"
  },
  {
    "phrase": "get an award",
    "target": "result = 'Winner'"
  },
  {
    "phrase": "assistant location manager",
    "target": "role = 'assistant location manager'"
  },
  {
    "phrase": "nominated",
    "target": "result = 'Nominee'"
  },
  {
    "phrase": "the most nominations",
    "target": "max(count(episode_id where result = 'Nominee'))"
  },
  {
    "phrase": "additional crew",
    "target": "role = 'Additional Crew'"
  },
  {
    "phrase": "72 10-star votes",
    "target": "stars = 10 and votes = 72"
  },
  {
    "phrase": "6-star vote",
    "target": "stars = 6"
  },
  {
    "phrase": "the best television episode award",
    "target": "award = 'Best Television Episode'"
  },
  {
    "phrase": "the edgar category",
    "target": "award_category = 'Edgar'"
  },
  {
    "phrase": "rene balcer",
    "target": "name = 'Rene Balcer'"
  },
  {
    "phrase": "the winner",
    "target": "result = 'Winner'"
  },
  {
    "phrase": "the television",
    "target": "award = 'Television'"
  },
  {
    "phrase": "silver gavel award",
    "target": "award_category = 'Silver Gavel Award'"
  },
  {
    "phrase": "writer",
    "target": "role = 'writer'"
  },
  {
    "phrase": "the law and order series",
    "target": "series = 'Law and Order'"
  },
  {
    "phrase": "the outstanding guest actress in a drama series award",
    "target": "award = 'Outstanding Guest Actress in a Drama Series'"
  },
  {
    "phrase": "the 1999",
    "target": "year = 1999"
  },
  {
    "phrase": "primetime emmy awards",
    "target": "organization = 'Primetime Emmy Awards'"
  },
  {
    "phrase": "produced",
    "target": "role = 'producer'"
  },
  {
    "phrase": "american",
    "target": "birth_country = 'USA'"
  },
  {
    "phrase": "uncredited",
    "target": "credited = ''"
  },
  {
    "phrase": "the role of the president of nbc west coast",
    "target": "role = 'president of NBC West Coast'"
  },
  {
    "phrase": "the first episode",
    "target": "episode = 1"
  },
  {
    "phrase": "from canada",
    "target": "birth_country = Canada"
  },
  {
    "phrase": "credit name",
    "target": "name"
  },
  {
    "phrase": "award title",
    "target": "title"
  },
  {
    "phrase": "at least two awards",
    "target": "count(role) >1"
  },
  {
    "phrase": "received an award",
    "target": "result = 'Winner'"
  },
  {
    "phrase": "episode number",
    "target": "episode"
  },
  {
    "phrase": "nominated for an award but not win",
    "target": "result = 'Nominee'"
  },
  {
    "phrase": "the last episode",
    "target": "episode = 24"
  },
  {
    "phrase": "10 stars vote",
    "target": "stars = 10"
  },
  {
    "phrase": "the most award won",
    "target": "max(episode_id where result = 'Winner')"
  },
  {
    "phrase": "credit displayed",
    "target": "credited = 'true'"
  },
  {
    "phrase": "from episode 1 until 10",
    "target": "episode > = 1 AND episode < = 10"
  },
  {
    "phrase": "mafia keyword",
    "target": "Keyword = 'mafia'"
  },
  {
    "phrase": "received award",
    "target": "result = 'Winner'"
  },
  {
    "phrase": "the highest percentage",
    "target": "max(percent)"
  },
  {
    "phrase": "winner",
    "target": "result = 'Winner'"
  },
  {
    "phrase": "television award",
    "target": "award = 'Television'"
  },
  {
    "phrase": "continent",
    "target": "birth_country"
  },
  {
    "phrase": "nominee",
    "target": "result = 'Nominee'"
  },
  {
    "phrase": "the role of katrina ludlow",
    "target": "role = 'Katrina Ludlow'"
  },
  {
    "phrase": "the role of a teleplay",
    "target": "role = 'teleplay'"
  },
  {
    "phrase": "best television episode",
    "target": "award = 'Best Television Episode'"
  },
  {
    "phrase": "date of birth",
    "target": "birthdate"
  },
  {
    "phrase": "outstanding costume design for a series",
    "target": "award = 'Outstanding Costume Design for a Series'"
  },
  {
    "phrase": "the highest total number of viewer votes",
    "target": "max(sum(votes))"
  },
  {
    "phrase": "portraying alex brown",
    "target": "role = 'Alex Brown'"
  },
  {
    "phrase": "has been credited",
    "target": "credited = 'true'"
  },
  {
    "phrase": "place of birth",
    "target": "birth_place"
  },
  {
    "phrase": "actor with the number nm0007064",
    "target": "person_id = 'nm007064'"
  },
  {
    "phrase": "has not been credited",
    "target": "credited = ''"
  },
  {
    "phrase": "the role of a narrator",
    "target": "role = 'narrator'"
  },
  {
    "phrase": "the episode shield",
    "target": "title = 'Shield'"
  },
  {
    "phrase": "a height of over 1.80m",
    "target": "height_meters > 1.80"
  },
  {
    "phrase": "the two keywords nun and priest",
    "target": "keyword = 'nun' or keyword = 'priest'"
  },
  {
    "phrase": "awarded best television episode",
    "target": "award = 'Best Television Episode' and result = 'Winner'"
  },
  {
    "phrase": "the second highest positive viewer comments",
    "target": "rating = 8.5"
  },
  {
    "phrase": "most enjoyed by the viewers",
    "target": "stars = 10"
  },
  {
    "phrase": "2008/3/11",
    "target": "date = '2008-03-11'"
  },
  {
    "phrase": "height",
    "target": "DESCRIPTION = 'Body Height' from observations"
  },
  {
    "phrase": "the highest systolic blood pressure",
    "target": "MAX(DESCRIPTION = 'Systolic Blood Pressure') from observations"
  },
  {
    "phrase": "systolic blood pressure",
    "target": "DESCRIPTION = 'Systolic Blood Pressure'"
  },
  {
    "phrase": "medication that are prescribed",
    "target": "DESCRIPTION from medications"
  },
  {
    "phrase": "why need to take acetaminophen",
    "target": "REASONDESCRIPTION  where DESCRIPTION like 'Acetaminophen%' from medications"
  },
  {
    "phrase": "medication",
    "target": "DESCRIPTION from medications"
  },
  {
    "phrase": "streptococcal sore throat",
    "target": "REASONDESCRIPTION like 'Streptococcal sore throat%'"
  },
  {
    "phrase": "condition on 2009/1/8",
    "target": "DESCRIPTION from conditions where START = '2009-01-08'"
  },
  {
    "phrase": "body height status",
    "target": "DESCRIPTION = 'Body Height' from observations"
  },
  {
    "phrase": "on 2010/8/2",
    "target": "DATE = '2010-08-02'"
  },
  {
    "phrase": "reason why take leucovorin 100 mg injection",
    "target": "REASONDESCRIPTION where DESCRIPTION = 'Leucovorin 100 MG Injection'"
  },
  {
    "phrase": "on 1970/12/19",
    "target": "START = '1970-12-19'"
  },
  {
    "phrase": "condition no. 64859006",
    "target": "conditions where CODE = '64859006'"
  },
  {
    "phrase": "condition no. 368581000119106",
    "target": "conditions where CODE = '368581000119106'"
  },
  {
    "phrase": "on 2009/8/9",
    "target": "DATE = '2009-08-09'"
  },
  {
    "phrase": "in the year of 2011",
    "target": "BILLABLEPERIOD between '2010-12-31' and '2012-01-01'"
  },
  {
    "phrase": "name of the patient implies full name and",
    "target": "first, last"
  },
  {
    "phrase": "on 1947/9/11",
    "target": "BILLABLEPERIOD = '1947-09-11'"
  },
  {
    "phrase": "encounter",
    "target": "DESCRIPTION from encounters"
  },
  {
    "phrase": "on 2008/10/25",
    "target": "DATE = '2008-10-25'"
  },
  {
    "phrase": "kind of condition",
    "target": "DESCRIPTION from conditions"
  },
  {
    "phrase": "from 2016/9/24 to 2016/10/10",
    "target": "START = '2016-09-24' and STOP = '2016-10-10'"
  },
  {
    "phrase": "standard pregnancy test",
    "target": "DESCRIPTION = 'Standard pregnancy test' from procedures"
  },
  {
    "phrase": "id of the patient",
    "target": "PATIENT from allergies where STOP is not null"
  },
  {
    "phrase": "the longest allergy period",
    "target": "MAX(SUBTRACT((SUBSTR(STOP, - 2, 1)! = '9' then substr(STOP, length(STOP) - 1) + 2000 end), (SUBSTR(START, - 2, 1) = '9' then substr(START, length(START) - 1) + 1900 else substr(START, length(START) - 1) + 2000 end)))"
  },
  {
    "phrase": "diabetes that started in 1988",
    "target": "DESCRIPTION = 'Diabetes' from conditions and START like '1988%'"
  },
  {
    "phrase": "hypertension",
    "target": "DESCRIPTION = 'Hypertension'"
  },
  {
    "phrase": "most recently",
    "target": "MAX(START)"
  },
  {
    "phrase": "the most common allergy",
    "target": "MAX(COUNT(DESCRIPTION)) from allergies"
  },
  {
    "phrase": "id of the tallest patient/s",
    "target": "PATIENT from observations where MAX(DESCRIPTION = 'Body Height')"
  },
  {
    "phrase": "the most common condition",
    "target": "MAX(COUNT(DESCRIPTION))"
  },
  {
    "phrase": "ibuprofen 200mg oral tablet",
    "target": "DESCRIPTION = 'Ibuprofen 200 MG Oral Tablet' from medications"
  },
  {
    "phrase": "started in 2016",
    "target": "START like '2016%'"
  },
  {
    "phrase": "stopped taking the medicine after exactly one month",
    "target": "SUBTRACT(strftime('%m', STOP), strftime('%m', START)) = 1"
  },
  {
    "phrase": "pneumonia",
    "target": "DESCRIPTION = 'Pneumonia' from conditions"
  },
  {
    "phrase": "yaz 28 day pack",
    "target": "DESCRIPTION = 'Yaz 28 Day Pack' from medications"
  },
  {
    "phrase": "started taking in 2011",
    "target": "START like '2011%'"
  },
  {
    "phrase": "immunized with dtap",
    "target": "DESCRIPTION = 'DTaP' from immunizations"
  },
  {
    "phrase": "in 2013",
    "target": "DATE like '2013%'"
  },
  {
    "phrase": "patient with the most prevalent condition",
    "target": "patient where MAX(PREVALENCE RATE)"
  },
  {
    "phrase": "started recently",
    "target": "MAX(START)"
  },
  {
    "phrase": "condition that has a prevalence percentage of 18.8%",
    "target": "PREVALENCE PERCENTAGE = 18.8"
  },
  {
    "phrase": "immunized with meningococcal mcv4p",
    "target": "DESCRIPTION = 'meningococcal MCV4P' from immunizations"
  },
  {
    "phrase": "viral sinusitis disorder",
    "target": "DESCRIPTION = 'Viral sinusitis (disorder)' from conditions"
  },
  {
    "phrase": "the lowest body mass index in kg/m2",
    "target": "DESCRIPTION = Body Mass Index from observations where MIN(VALUE) and UNITS = 'kg/m2'"
  },
  {
    "phrase": "age",
    "target": "SUBTRACT(strftime('%Y', deathdate), strftime('%Y', birthdate))"
  },
  {
    "phrase": "oxaliplatin 5 mg/ml [eloxatin]",
    "target": "medications where DESCRIPTION = 'oxaliplatin 5 MG/ML [Eloxatin]'"
  },
  {
    "phrase": "stroke",
    "target": "conditions where DESCRIPTION = 'Stroke'"
  },
  {
    "phrase": "asian",
    "target": "race like 'asian%'"
  },
  {
    "phrase": "allergic to peanuts",
    "target": "allergies where DESCRIPTION = 'Allergy to peanuts'"
  },
  {
    "phrase": "average diastolic blood pressure",
    "target": "AVG(VALUE) where DESCRIPTION = 'Diastolic Blood Pressure' from observations"
  },
  {
    "phrase": "medicine prescribed",
    "target": "DESCRIPTION from medications"
  },
  {
    "phrase": "social security number 999-94-3751",
    "target": "ssn = '999-94-3751'"
  },
  {
    "phrase": "social security number",
    "target": "ssn"
  },
  {
    "phrase": "irish",
    "target": "ethnicity = 'irish'"
  },
  {
    "phrase": "allergic to grass pollen",
    "target": "allergies where DESCRIPTION = 'Allergy to grass pollen'"
  },
  {
    "phrase": "condition",
    "target": "DESCRIPTION from conditions"
  },
  {
    "phrase": "the oldest patient",
    "target": "MAX(SUBTRACT(strftime('%Y', deathdate), strftime('%Y', birthdate)))"
  },
  {
    "phrase": "glucose level",
    "target": "VALUE, UNITS where DESCRIPTION = 'Glucose' from observations"
  },
  {
    "phrase": "patients full name",
    "target": "first, last"
  },
  {
    "phrase": "extraction of wisdom tooth",
    "target": "DESCRIPTION = 'Extraction of wisdom tooth' from procedures"
  },
  {
    "phrase": "allergy to soy",
    "target": "allergies where DESCRIPTION = 'Allergy to soya'"
  },
  {
    "phrase": "dtap immunization",
    "target": "immunizations where DESCRIPTION = 'DTaP'"
  },
  {
    "phrase": "who implies the full name of the patient which",
    "target": "first, last"
  },
  {
    "phrase": "clopidogrel 75 mg oral tablet",
    "target": "medications where DESCRIPTION = 'Clopidogrel 75 MG Oral Tablet'"
  },
  {
    "phrase": "for over 10 years",
    "target": "SUBTRACT(strftime('%Y', STOP), strftime('%Y', START)) > 10"
  },
  {
    "phrase": "medications",
    "target": "DESCRIPTION from medications"
  },
  {
    "phrase": "third-degree burn",
    "target": "conditions where DESCRIPTION = 'Third degree burn'"
  },
  {
    "phrase": "allergy to mould",
    "target": "allergies where DESCRIPTION = 'Allergy to mould'"
  },
  {
    "phrase": "on 6th june 2016",
    "target": "START = '6/6/16'"
  },
  {
    "phrase": "secondary malignant neoplasm of the colon",
    "target": "conditions where DESCRIPTION = 'Secondary malignant neoplasm of colon'"
  }
];

/** Common join key pairings mined from foreign key schemas across 69 databases */
export const COMMON_JOIN_KEY_NAMES: string[] = [
  'id', 'order_id', 'customer_id', 'product_id', 'user_id', 'movie_id',
  'team_id', 'player_id', 'match_id', 'artist_id', 'album_id', 'track_id',
  'school_id', 'student_id', 'course_id', 'patient_id', 'category_id',
  'code', 'ref', 'key', 'dept_id', 'employee_id'
];

/** Lookup learned evidence for a normalized natural phrase */
export function lookupBirdEvidence(phrase: string): string | undefined {
  const norm = phrase.toLowerCase().trim().replace(/['"`]/g, '');
  const exact = BIRD_EVIDENCE_RULES.find(r => r.phrase === norm);
  if (exact) return exact.target;
  const partial = BIRD_EVIDENCE_RULES.find(r => norm.includes(r.phrase) || r.phrase.includes(norm));
  return partial?.target;
}

/** Check if phrase expresses a superlative metric intent */
export function matchBirdSuperlative(phrase: string): { metric?: string; dir?: 'desc' | 'asc'; agg?: string } | null {
  const p = phrase.toLowerCase();
  if (/\b(most|highest|maximum|top|greatest|best|largest|biggest)\b/.test(p)) {
    return { dir: 'desc', agg: 'max' };
  }
  if (/\b(least|lowest|minimum|bottom|worst|smallest|fewest)\b/.test(p)) {
    return { dir: 'asc', agg: 'min' };
  }
  if (/\b(longest)\b/.test(p)) {
    return { dir: 'desc', agg: 'max_len' };
  }
  if (/\b(shortest)\b/.test(p)) {
    return { dir: 'asc', agg: 'min_len' };
  }
  if (/\b(latest|newest|most\s+recent)\b/.test(p)) {
    return { dir: 'desc', agg: 'max_date' };
  }
  if (/\b(earliest|oldest|first)\b/.test(p)) {
    return { dir: 'asc', agg: 'min_date' };
  }
  return null;
}
